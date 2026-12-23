import type { PdfDictValue, PdfPageModel, PdfRefValue, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import {readPdfDocumentContentStreamAst} from './pdfDocumentContentAst.js';
import { pdfDictFromValue, pdfDictValue, pdfNameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

const fills=new Set(['f','F','f*','B','B*','b','b*','sh','Do','BI']);
const strokes=new Set(['S','s','B','B*','b','b*']);
const text=new Set(['Tj','TJ',"'",'"']);
const neutralGraphics={fill:1,stroke:1,mask:false,blend:false,mode:0,font:null,nonstrokePattern:null,strokePattern:null};

export function inspectPdfPageTransparency(document: PdfDocumentModel,page: PdfPageModel,signal: AbortSignal | undefined,inspectImage: ((...args: any[]) => any) | undefined,inspectPaint?: (event:any)=>void) {
    const objects=document.objects;
    const names=(value: any)=>pdfNameValue(resolvePdfValue(objects,value));
    const dict=(value: any)=>pdfDictFromValue(resolvePdfValue(objects,value));
    const entry=(owner: PdfDictValue | null,key: string)=>pdfDictValue(objects,owner,key);
    const reasons=new Set();
    const stack=new Set();
    let unresolved=false;
    let operationBudget=1_000_000;
    const resources=(pool: PdfDictValue,kind: string,name: string | null)=>entry(dict(entry(pool,kind)),name!);

    function nonNormal(value: Record<string, any>) {
        const name=names(Array.isArray(value) ? value[0] : value);
        return Boolean(name && name!=='Normal' && name!=='Compatible');
    }
    function extended(graphics: Record<string, any>,value: any) {
        const row=dict(value);
        if (!row) return;
        const fill=entry(row,'ca'), stroke=entry(row,'CA');
        if (typeof fill==='number' && Number.isFinite(fill)) graphics.fill=fill;
        if (typeof stroke==='number' && Number.isFinite(stroke)) graphics.stroke=stroke;
        if (row.entries.BM!==undefined) graphics.blend=nonNormal(entry(row,'BM') as Parameters<typeof nonNormal>[0]);
        if (row.entries.SMask!==undefined) graphics.mask=Boolean(dict(entry(row,'SMask')));
        const font=entry(row,'Font');
        if (Array.isArray(font)) graphics.font=dict(font[0]);
    }
    function draw(graphics: Record<string, any>,fill: boolean,stroke: boolean) {
        if (graphics.blend) reasons.add('blend-mode');
        if (graphics.mask) reasons.add('graphics-soft-mask');
        if (fill && graphics.fill<1) reasons.add('nonstroke-alpha');
        if (stroke && graphics.stroke<1) reasons.add('stroke-alpha');
    }
    function image(row: PdfDictValue,pool: PdfDictValue,reference: string | null) {
        if (inspectImage) {
            const space=names(entry(row,'ColorSpace')??entry(row,'CS'));
            const device=({G:'DeviceGray',RGB:'DeviceRGB',CMYK:'DeviceCMYK'})[space!]??space;
            if (['DeviceGray','DeviceRGB','DeviceCMYK'].includes(device!)) {
                const replacement=resources(pool,'ColorSpace',device!.replace('Device','Default'));
                const family=Array.isArray(replacement)?names(replacement[0]):undefined;
                const managed=family==='ICCBased'?isPdfStream(resolvePdfValue(objects,(replacement! as number[])[1])):
                    (family==='CalGray' && device==='DeviceGray' || family==='CalRGB' && device==='DeviceRGB')
                    && Boolean(dict((replacement! as number[])[1]));
                inspectImage(device,managed,reference);
            }
        }
        if (isPdfStream(entry(row,'SMask')) || (entry(row,'SMaskInData')! as number)>0) reasons.add('image-soft-mask');
    }
    function stream(value: any,pool: PdfDictValue,graphics: Record<string, any>,depth: number,type='form') {
        const item=resolvePdfValue(objects,value);
        if (!isPdfStream(item)) { unresolved=true; return; }
        if (depth>48 || stack.has(item)) { unresolved=true; return; }
        const group=dict(entry(item.dict,'Group'));
        if (names(entry(group,'S'))==='Transparency') reasons.add('transparency-group');
        const available=dict(entry(item.dict,'Resources')) ?? pool;
        stack.add(item);
        try {
            const ast=readPdfDocumentContentStreamAst(document,item);
            if(ast.opaque){unresolved=true;return}
            const state=type==='page' ? graphics : {state:{...graphics.state},saves:[]};
            visit(ast.nodes,available,state,depth,item);
        } catch (error) {
            signal?.throwIfAborted();
            unresolved=true;
        } finally { stack.delete(item); }
    }
    function pattern(value: Record<string, any>,pool: PdfDictValue,graphics: Record<string, any>,depth: number) {
        if (isPdfStream(value) && entry(value.dict,'PatternType')===1) stream(value,pool,graphics,depth);
        else {
            const row=dict(value);
            if (entry(row,'PatternType')===2 && entry(row,'ExtGState')) {
                const applied={...graphics.state};
                extended(applied,entry(row,'ExtGState'));
                draw(applied,true,false);
            }
        }
    }
    function visit(nodes: readonly any[],pool: PdfDictValue,graphic: Record<string, any>,depth: number,streamSource: PdfStreamValue) {
        for (const [index,node] of nodes.entries()) {
            if (--operationBudget<0) { unresolved=true; return; }
            if ((operationBudget&1023)===0) signal?.throwIfAborted();
            const {operator,operands}=node;
            const state=graphic.state;
            const first=operands[0];
            const name=names(operands.at(-1));
            if (inspectPaint && ['CS','cs','G','g','RG','rg','K','k'].includes(operator)) {
                const key=operator.toLowerCase();
                const space=key==='cs' ? first : {kind:'name',value:(({g:'DeviceGray',rg:'DeviceRGB',k:'DeviceCMYK'}) as Record<string, any>)[key]};
                state[key===operator?'fillSpace':'strokeSpace']={space,pool};
            }
            switch (operator) {
                case 'q': graphic.saves.push({...state}); continue;
                case 'Q': graphic.state=graphic.saves.pop() ?? {...neutralGraphics}; continue;
                case 'gs': {
                    const value=resources(pool,'ExtGState',name);
                    if (!value) unresolved=true;
                    else extended(state,value);
                    continue;
                }
                case 'Tf': state.font=dict(resources(pool,'Font',names(first))); continue;
                case 'Tr': if (Number.isInteger(first) && first>=0 && first<=7) state.mode=first; continue;
                case 'cs': case 'g': case 'rg': case 'k': case 'sc': state.nonstrokePattern=null; continue;
                case 'CS': case 'G': case 'RG': case 'K': case 'SC': state.strokePattern=null; continue;
                case 'scn': state.nonstrokePattern=name ? resources(pool,'Pattern',name) : null; continue;
                case 'SCN': state.strokePattern=name ? resources(pool,'Pattern',name) : null; continue;
            }
            let fill=fills.has(operator), stroke=strokes.has(operator);
            if (text.has(operator)) {
                if (!operands.flat().some((value: any)=>typeof value==='string' && value.length)) continue;
                if (names(entry(state.font,'Subtype'))==='Type3') {
                    const procedures=dict(entry(state.font,'CharProcs'));
                    const own=dict(entry(state.font,'Resources')) ?? pool;
                    for (const glyph of Object.values(procedures?.entries ?? {})) stream(glyph,own,graphic,depth+1);
                    fill=true;
                } else {
                    fill=[0,2,4,6].includes(state.mode);
                    stroke=[1,2,5,6].includes(state.mode);
                }
            }
            if (!fill && !stroke) continue;
            draw(state,fill,stroke);
            if (inspectPaint) {
                const observe=(kind: string,space: PdfValue | undefined,origin=pool,object?: PdfValue | undefined)=>inspectPaint({node,index,stream:streamSource,kind,space,pool:origin,object});
                const paint=(kind: string,selection: Record<string, any>)=>observe(kind,selection?.space ?? {kind:'name',value:'DeviceGray'},selection?.pool);
                if (operator==='Do' || operator==='BI') {
                    const object=operator==='BI' ? node.inlineImage : resources(pool,'XObject',name);
                    const row=object?.dict;
                    if (row && (operator==='BI' || names(entry(row,'Subtype'))==='Image')) {
                        if (entry(row,'ImageMask') || entry(row,'IM')) paint('mask',state.fillSpace);
                        else observe('image',row.entries.ColorSpace ?? row.entries.CS,pool,object);
                    } else if (row?.entries.Ref!==undefined) observe('reference',undefined,pool,object);
                } else if (operator==='sh') {
                    const shading=resources(pool,'Shading',name);
                    observe('shading',((shading as PdfStreamValue)?.dict ?? shading)?.entries?.ColorSpace,pool,shading);
                } else {
                    if (fill && !state.nonstrokePattern) paint('fill',state.fillSpace);
                    if (stroke && !state.strokePattern) paint('stroke',state.strokeSpace);
                }
            }
            if (operator==='Do') {
                const object=resources(pool,'XObject',name);
                if (!isPdfStream(object)) { unresolved=true; continue; }
                const subtype=names(entry(object.dict,'Subtype'));
                if (subtype==='Image') {
                    const raw=dict(entry(pool,'XObject'))?.entries[name!];
                    image(object.dict,pool,(raw as PdfRefValue)?.kind==='ref'?(raw as PdfRefValue).objectNumber+':'+(raw as PdfRefValue).generationNumber:name);
                }
                else if (subtype==='Form') stream(object,pool,graphic,depth+1);
            } else if (operator==='BI') image(node.inlineImage?.dict,pool,'BI');
            else if (operator!=='sh') {
                if (fill && state.nonstrokePattern) pattern(state.nonstrokePattern,pool,graphic,depth+1);
                if (stroke && state.strokePattern) pattern(state.strokePattern,pool,graphic,depth+1);
            }
        }
    }
    function annotationAppearance(value: PdfValue,depth=0) {
        if (depth>4) { unresolved=true; return; }
        const appearance=resolvePdfValue(objects,value);
        if (isPdfStream(appearance)) stream(appearance,page.resources,{state:{...neutralGraphics},saves:[]},1);
        else for (const child of Object.values(dict(appearance)?.entries ?? {})) annotationAppearance(child,depth+1);
    }

    signal?.throwIfAborted();
    const graphics={state:{...neutralGraphics},saves:[]};
    for (const item of page.contents) stream(item,page.resources,graphics,0,'page');
    const annots=entry(page.dict,'Annots');
    for (const value of Array.isArray(annots) ? annots : []) {
        const annotation=dict(value);
        if (inspectPaint && (!((entry(annotation,'F')! as number)&4) || (entry(annotation,'F')! as number)&3)) continue;
        if (nonNormal(entry(annotation,'BM') as Parameters<typeof nonNormal>[0])) reasons.add('annotation-blend-mode');
        const appearance=dict(entry(annotation,'AP'));
        for (const key of inspectPaint ? ['N'] : ['N','R','D']) if (appearance?.entries[key]!==undefined) annotationAppearance(entry(appearance,key)!);
    }
    return {page:page.pageNumber,...(inspectPaint && {unresolved}),containsTransparency:reasons.size ? true : unresolved ? null : false,reasons:[...reasons]};
}
