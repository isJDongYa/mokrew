/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import type { PdfDictValue, PdfPageModel, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import {readPdfDocumentContentStreamAst} from './pdfDocumentContentAst.js';
import { pdfDictFromValue, pdfDictValue, pdfNameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import type { PdfContentAstNode, PdfInlineImageOperation } from '../pdfTypes.js';
import { isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

const fills=new Set(['f','F','f*','B','B*','b','b*','sh','Do','BI']);
const strokes=new Set(['S','s','B','B*','b','b*']);
const text=new Set(['Tj','TJ',"'",'"']);
type ColorSelection = { space: PdfValue|undefined; pool:PdfDictValue };
type GraphicsState = {
    fill:number; stroke:number; mask:boolean; blend:boolean; mode:number; font:PdfDictValue|null;
    fillSpace?:ColorSelection; strokeSpace?:ColorSelection;
    strokePattern:PdfValue|undefined; nonstrokePattern:PdfValue|undefined;
};
type Graphics = { state:GraphicsState; saves:GraphicsState[] };
export type PdfPaint = {
    node:PdfContentAstNode & {nodeId?:string}; index:number; stream:PdfStreamValue;
    kind:'fill'|'stroke'|'mask'|'shading'|'reference'|'image'; space:PdfValue|undefined;
    pool:PdfDictValue; object?:PdfStreamValue|PdfDictValue|PdfInlineImageOperation;
};
type ImageObserver = (device:string, managed:boolean, reference:string|null)=>void;
const neutralGraphics:GraphicsState={fill:1,stroke:1,mask:false,blend:false,mode:0,font:null,nonstrokePattern:null,strokePattern:null};

export function inspectPdfPageTransparency(document: PdfDocumentModel,page: PdfPageModel,signal: AbortSignal | undefined,inspectImage: ImageObserver | undefined,inspectPaint?: (event:PdfPaint)=>void) {
    const objects=document.objects;
    const names=(value: PdfValue | undefined)=>pdfNameValue(resolvePdfValue(objects,value));
    const dict=(value: PdfValue | undefined)=>pdfDictFromValue(resolvePdfValue(objects,value));
    const entry=(owner: PdfDictValue | null,key: string)=>pdfDictValue(objects,owner,key);
    const reasons=new Set<string>();
    const stack=new Set<PdfStreamValue>();
    let unresolved=false;
    let operationBudget=1_000_000;
    const resources=(pool: PdfDictValue,kind: string,name: string | null)=>name===null ? undefined : entry(dict(entry(pool,kind)),name);

    function nonNormal(value: PdfValue | undefined) {
        const name=names(Array.isArray(value) ? value[0] : value);
        return Boolean(name && name!=='Normal' && name!=='Compatible');
    }
    function extended(graphics: GraphicsState,value: PdfValue | undefined) {
        const row=dict(value);
        if (!row) return;
        const fill=entry(row,'ca'), stroke=entry(row,'CA');
        if (typeof fill==='number' && Number.isFinite(fill)) graphics.fill=fill;
        if (typeof stroke==='number' && Number.isFinite(stroke)) graphics.stroke=stroke;
        if (row.entries.BM!==undefined) graphics.blend=nonNormal(entry(row,'BM'));
        if (row.entries.SMask!==undefined) graphics.mask=Boolean(dict(entry(row,'SMask')));
        const font=entry(row,'Font');
        if (Array.isArray(font)) graphics.font=dict(font[0]);
    }
    function draw(graphics: GraphicsState,fill: boolean,stroke: boolean) {
        if (graphics.blend) reasons.add('blend-mode');
        if (graphics.mask) reasons.add('graphics-soft-mask');
        if (fill && graphics.fill<1) reasons.add('nonstroke-alpha');
        if (stroke && graphics.stroke<1) reasons.add('stroke-alpha');
    }
    function image(row: PdfDictValue,pool: PdfDictValue,reference: string | null) {
        if (inspectImage) {
            const space=names(entry(row,'ColorSpace')??entry(row,'CS'));
            const device=space==='G'?'DeviceGray':space==='RGB'?'DeviceRGB':space==='CMYK'?'DeviceCMYK':space;
            if (device && ['DeviceGray','DeviceRGB','DeviceCMYK'].includes(device)) {
                const replacement=resources(pool,'ColorSpace',device.replace('Device','Default'));
                const [rawFamily,profile]=Array.isArray(replacement)?replacement:[];
                const family=names(rawFamily);
                const managed=family==='ICCBased'?isPdfStream(resolvePdfValue(objects,profile)):
                    (family==='CalGray' && device==='DeviceGray' || family==='CalRGB' && device==='DeviceRGB')
                    && Boolean(dict(profile));
                inspectImage(device,managed,reference);
            }
        }
        const mask=entry(row,'SMaskInData');
        if (isPdfStream(entry(row,'SMask')) || (typeof mask==='number' && mask>0)) reasons.add('image-soft-mask');
    }
    function stream(value: PdfValue | undefined,pool: PdfDictValue,graphics: Graphics,depth: number,type='form') {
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
    function pattern(value: PdfValue,pool: PdfDictValue,graphics: Graphics,depth: number) {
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
    function visit(nodes: readonly PdfContentAstNode[],pool: PdfDictValue,graphic: Graphics,depth: number,streamSource: PdfStreamValue) {
        for (const [index,node] of nodes.entries()) {
            if (--operationBudget<0) { unresolved=true; return; }
            if ((operationBudget&1023)===0) signal?.throwIfAborted();
            const {operator,operands}=node;
            const state=graphic.state;
            const first=operands[0];
            const name=names(operands.at(-1));
            if (inspectPaint && ['CS','cs','G','g','RG','rg','K','k'].includes(operator)) {
                const key=operator.toLowerCase();
                const space: PdfValue|undefined=key==='cs' ? first :
                    {kind:'name',value:key==='g'?'DeviceGray':key==='rg'?'DeviceRGB':'DeviceCMYK'};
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
                case 'Tr': if (typeof first==='number' && Number.isInteger(first) && first>=0 && first<=7) state.mode=first; continue;
                case 'cs': case 'g': case 'rg': case 'k': case 'sc': state.nonstrokePattern=null; continue;
                case 'CS': case 'G': case 'RG': case 'K': case 'SC': state.strokePattern=null; continue;
                case 'scn': state.nonstrokePattern=name ? resources(pool,'Pattern',name) : null; continue;
                case 'SCN': state.strokePattern=name ? resources(pool,'Pattern',name) : null; continue;
            }
            let fill=fills.has(operator), stroke=strokes.has(operator);
            if (text.has(operator)) {
                if (!operands.flat().some(value=>typeof value==='string' && value.length)) continue;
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
                const observe=(kind: PdfPaint['kind'],space: PdfValue | undefined,origin=pool,object?: PdfPaint['object'])=>inspectPaint({node,index,stream:streamSource,kind,space,pool:origin,...(object !== undefined && { object })});
                const paint=(kind: PdfPaint['kind'],selection: ColorSelection|undefined)=>observe(kind,selection?.space ?? {kind:'name',value:'DeviceGray'},selection?.pool);
                if (operator==='Do' || operator==='BI') {
                    const xobject=resources(pool,'XObject',name);
                    const object=operator==='BI' ? node.inlineImage : isPdfStream(xobject) ? xobject : undefined;
                    const row=object?.dict;
                    if (row && (operator==='BI' || names(entry(row,'Subtype'))==='Image')) {
                        if (entry(row,'ImageMask') || entry(row,'IM')) paint('mask',state.fillSpace);
                        else observe('image',row.entries.ColorSpace ?? row.entries.CS,pool,object);
                    } else if (row?.entries.Ref!==undefined) observe('reference',undefined,pool,object);
                } else if (operator==='sh') {
                    const shading=resources(pool,'Shading',name);
                    const object=isPdfStream(shading)?shading:pdfDictFromValue(shading)??undefined;
                    observe('shading',(isPdfStream(object)?object.dict:object)?.entries.ColorSpace,pool,object);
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
                    const raw=name===null ? undefined : dict(entry(pool,'XObject'))?.entries[name];
                    image(object.dict,pool,isPdfRef(raw)?raw.objectNumber+':'+raw.generationNumber:name);
                }
                else if (subtype==='Form') stream(object,pool,graphic,depth+1);
            } else if (operator==='BI') {
                if(node.inlineImage)image(node.inlineImage.dict,pool,'BI');
                else unresolved=true;
            }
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
        const flags=entry(annotation,'F');
        if (inspectPaint && (typeof flags!=='number' || !(flags&4) || flags&3)) continue;
        if (nonNormal(entry(annotation,'BM'))) reasons.add('annotation-blend-mode');
        const appearance=dict(entry(annotation,'AP'));
        for (const key of inspectPaint ? ['N'] : ['N','R','D']) {
            const value=entry(appearance,key);
            if(value!==undefined)annotationAppearance(value);
        }
    }
    return {page:page.pageNumber,...(inspectPaint && {unresolved}),containsTransparency:reasons.size ? true : unresolved ? null : false,reasons:[...reasons]};
}
