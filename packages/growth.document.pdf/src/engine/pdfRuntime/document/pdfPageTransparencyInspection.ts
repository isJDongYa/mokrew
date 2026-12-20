// @ts-nocheck
import { parsePdfContentStreamAst } from '../content/pdfContentStream.js';
import { decodePdfStream } from '../content/pdfStreamContexts.js';
import { pdfDictFromValue, pdfDictValue, pdfNameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

const fills=new Set(['f','F','f*','B','B*','b','b*','sh','Do','BI']);
const strokes=new Set(['S','s','B','B*','b','b*']);
const text=new Set(['Tj','TJ',"'",'"']);
const neutralGraphics={fill:1,stroke:1,mask:false,blend:false,mode:0,font:null,nonstrokePattern:null,strokePattern:null};

export function inspectPdfPageTransparency(document,page,signal) {
    const objects=document.objects;
    const names=value=>pdfNameValue(resolvePdfValue(objects,value));
    const dict=value=>pdfDictFromValue(resolvePdfValue(objects,value));
    const entry=(owner,key)=>pdfDictValue(objects,owner,key);
    const reasons=new Set();
    const stack=new Set();
    const cache=new Map();
    let unresolved=false;
    let operationBudget=1_000_000;
    const resources=(pool,kind,name)=>entry(dict(entry(pool,kind)),name);

    function nonNormal(value) {
        if (Array.isArray(value)) return value.length!==1 || names(value[0])!=='Normal';
        const name=names(value);
        return Boolean(name && name!=='Normal');
    }
    function extended(graphics,value) {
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
    function draw(graphics,fill,stroke) {
        if (graphics.blend) reasons.add('blend-mode');
        if (graphics.mask) reasons.add('graphics-soft-mask');
        if (fill && graphics.fill<1) reasons.add('nonstroke-alpha');
        if (stroke && graphics.stroke<1) reasons.add('stroke-alpha');
    }
    function image(row) {
        if (isPdfStream(entry(row,'SMask')) || entry(row,'SMaskInData')>0) reasons.add('image-soft-mask');
    }
    function stream(value,pool,graphics,depth,type='form') {
        const item=resolvePdfValue(objects,value);
        if (!isPdfStream(item)) { unresolved=true; return; }
        if (depth>48 || stack.has(item)) { unresolved=true; return; }
        const group=dict(entry(item.dict,'Group'));
        if (names(entry(group,'S'))==='Transparency') reasons.add('transparency-group');
        const available=dict(entry(item.dict,'Resources')) ?? pool;
        stack.add(item);
        try {
            if (!cache.has(item)) cache.set(item,parsePdfContentStreamAst(decodePdfStream(item,document.objects)).nodes);
            const state=type==='page' ? graphics : {state:{...graphics.state},saves:[]};
            visit(cache.get(item),available,state,depth);
        } catch (error) {
            signal?.throwIfAborted();
            unresolved=true;
        } finally { stack.delete(item); }
    }
    function pattern(value,pool,graphics,depth) {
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
    function visit(nodes,pool,graphic,depth) {
        for (const node of nodes) {
            if (--operationBudget<0) { unresolved=true; return; }
            if ((operationBudget&1023)===0) signal?.throwIfAborted();
            const {operator,operands}=node;
            const state=graphic.state;
            const first=operands[0];
            const name=names(operands.at(-1));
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
            if (operator==='Do') {
                const object=resources(pool,'XObject',name);
                if (!isPdfStream(object)) { unresolved=true; continue; }
                const subtype=names(entry(object.dict,'Subtype'));
                if (subtype==='Image') image(object.dict);
                else if (subtype==='Form') stream(object,pool,graphic,depth+1);
            } else if (operator==='BI') image(node.inlineImage?.dict);
            else if (operator!=='sh') {
                if (fill && state.nonstrokePattern) pattern(state.nonstrokePattern,pool,graphic,depth+1);
                if (stroke && state.strokePattern) pattern(state.strokePattern,pool,graphic,depth+1);
            }
        }
    }
    function annotationAppearance(value,depth=0) {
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
        if (nonNormal(entry(annotation,'BM'))) reasons.add('annotation-blend-mode');
        const appearance=dict(entry(annotation,'AP'));
        for (const key of ['N','R','D']) if (appearance?.entries[key]!==undefined) annotationAppearance(entry(appearance,key));
    }
    return {page:page.pageNumber,containsTransparency:reasons.size ? true : unresolved ? null : false,reasons:[...reasons]};
}
