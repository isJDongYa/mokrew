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
import { isList } from '@mokrew/contracts/field-values';
import { createPdfOptionalContentVisibilityContext } from '../content/pdfOptionalContentVisibility.js';
import { applyPdfDocumentAstMutation, readPdfAstContentStream, replacePdfContentStreamAstNodes } from '../document/pdfDocumentAst.js';
import { inspectReachablePdfValues } from '../document/pdfFullRewrite.js';
import { pdfNameValue, pdfDictFromValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfValue, isPdfDict, isPdfRef, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

type Model=ReturnType<typeof import('../document/pdfDocumentAst.js').parsePdfDocumentAst>['model'];
type Dictionary=import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue;
export const cleanScopes=['hiddenLayers','discussion','javascript','formValues'] as const;
const fieldKeys=['V','DV','RV','I','TI','AS','AP','Contents'];
const discussionTypes=new Set(['Text','FreeText','Line','Square','Circle','Polygon','PolyLine','Highlight',
    'Underline','Squiggly','StrikeOut','Stamp','Caret','Ink','Sound']);
const unsafeLayers='无法单独移除使用共享资源、嵌套内容或图形状态的隐藏图层，未生成副本。';

export function inspectCleanScope(model:Model, values=inspectReachablePdfValues(model)) {
    const dicts=values.filter(isPdfDict);
    const resolve=(v:PdfValue | undefined)=>model.resolve(v);
    const form=pdfDictFromValue(resolve(model.catalog.entries.AcroForm));
    const names=pdfDictFromValue(resolve(model.catalog.entries.Names));
    const scripts=new Set(dicts.filter(d=>pdfNameValue(resolve(d.entries.S))==='JavaScript'||d.entries.JS!==undefined));
    const notes=new Set<Dictionary>();
    const fields=new Set<Dictionary>();
    const roots=resolve(form?.entries?.Fields);
    const stack=isList(roots)?[...roots]:[];
    for(const d of dicts){
        const type=pdfNameValue(resolve(d.entries.Subtype));
        if(type==='Widget'||d.entries.FT!==undefined) stack.push(d);
        if((d.entries.Rect!==undefined||pdfNameValue(d.entries.Type)==='Annot') &&
            (discussionTypes.has(type ?? '')||d.entries.IRT!==undefined)) notes.add(d);
    }
    for(const d of dicts) if(pdfNameValue(resolve(d.entries.Subtype))==='Popup'){
        const parent=resolve(d.entries.Parent);
        if(isPdfDict(parent)&&notes.has(parent)) notes.add(d);
    }
    let invalidField=form?.entries?.Fields!==undefined&&!isList(roots);
    while(stack.length){
        const field=resolve(stack.pop());
        if(!isPdfDict(field)){invalidField=true;continue}
        if(fields.has(field))continue;
        fields.add(field);
        const kids=resolve(field.entries.Kids);
        if(isList(kids))for(const child of kids)stack.push(child);
        else if(field.entries.Kids!==undefined)invalidField=true;
    }
    const layers=pdfDictFromValue(resolve(model.catalog.entries.OCProperties));
    const refs=resolve(layers?.entries?.OCGs);
    const context=createPdfOptionalContentVisibilityContext(model,{usage:'View'});
    const hidden=new Set<Dictionary>();
    if(isList(refs)) for(const ref of refs) {
        const group=resolve(ref);
        if(isPdfDict(group)&&!context.isOptionalContentVisible(ref,undefined))hidden.add(group);
    }
    const counts={
        hiddenLayers:hidden.size,discussion:notes.size,
        javascript:scripts.size+Number(names?.entries?.JavaScript!==undefined),
        formValues:[...fields].filter(d=>fieldKeys.some(key=>d.entries[key]!==undefined)).length,
    };
    return {counts,hidden,form,fields,invalidField,notes,names,scripts,dicts,layers,refs};
}

// Only discard self-contained marked sections. Dropping the /OCG entry alone
// could expose all of the supposedly hidden text on the next open.
export function stripHiddenSections(ast:Parameters<typeof readPdfAstContentStream>[0]){
    const model=ast.model;
    const {hidden,dicts,layers,refs}=inspectCleanScope(model);
    const config=model.resolve(layers?.entries?.D);
    if(!isList(refs)||!isPdfDict(config)||pdfNameValue(config.entries.BaseState)==='Unchanged'||model.catalog.entries.StructTreeRoot!==undefined||
        refs.some(ref=>!isPdfRef(ref)||pdfNameValue(pdfDictFromValue(model.resolve(ref))?.entries.Type)!=='OCG')||
        dicts.some(d=>d.entries.OC!==undefined||pdfNameValue(d.entries.Type)==='OCMD'||
            pdfNameValue(d.entries.S)==='SetOCGState')||
        valuesHaveNestedContent(ast))throw new Error(unsafeLayers);
    const seen=new Set<string>();
    const contentStreams: { ref: import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue; ast: import('../document/pdfDocumentContentAst.js').ContentAst }[]=[];
    for(const page of model.getPages()){
        const raw=page.dict.entries.Contents;
        if(raw===undefined) continue;
        const items=model.resolve(raw);
        const resources=pdfDictFromValue(model.resolve(page.resources));
        const properties=pdfDictFromValue(model.resolve(resources?.entries.Properties));
        for(const ref of isList(items)?items:[raw]){
            if(!isPdfRef(ref)||seen.has(ref.objectNumber+':'+ref.generationNumber))throw new Error(unsafeLayers);
            seen.add(ref.objectNumber+':'+ref.generationNumber);
            const source=readPdfAstContentStream(ast,ref);
            if(!source||source.opaque||source.trailingOperandCount)throw new Error(unsafeLayers);
            const keep: typeof source.nodes[number][]=[];
            let removing=false, depth=0, saved=0, text=false, path=false;
            for(const node of source.nodes){
                const {operator:op,operands}=node;
                if(!node.supported||node.operandError)throw new Error(unsafeLayers);
                if(op==='BDC'||op==='BMC'){
                    if(removing)throw new Error(unsafeLayers);
                    depth++;
                    if(pdfNameValue(operands[0])==='OC'){
                        const ref=properties?.entries[pdfNameValue(operands[1]) ?? ''];
                        const group=model.resolve(ref);
                        if(!isPdfRef(ref)||!isPdfDict(group)||!refs.some(entry=>model.resolve(entry)===group))throw new Error(unsafeLayers);
                        if(hidden.has(group)){
                            if(text||path)throw new Error(unsafeLayers);
                            removing=true;
                            continue;
                        }
                    }
                }
                if(op==='EMC'){
                    if(--depth<0)throw new Error(unsafeLayers);
                    if(removing){
                        if(saved||text||path)throw new Error(unsafeLayers);
                        removing=false;
                        continue;
                    }
                }
                if(op==='BT')text=true;
                if(op==='ET')text=false;
                if(['m','l','c','v','y','h','re'].includes(op))path=true;
                if(['S','s','f','F','f*','B','B*','b','b*','n'].includes(op))path=false;
                if(!removing){keep.push(node);continue}
                if(op==='q')saved++;
                if(!saved || ['Do','gs','sh','scn','SCN','DP','MP','CS','cs','BX','EX'].includes(op))throw new Error(unsafeLayers);
                if(op==='Q')saved--;
            }
            if(depth||removing)throw new Error(unsafeLayers);
            if(keep.length!==source.nodes.length)contentStreams.push({ref,ast:replacePdfContentStreamAstNodes(source,keep)});
        }
    }
    return contentStreams.length?applyPdfDocumentAstMutation(ast,{objects:[],contentStreams}):ast;
}

function valuesHaveNestedContent(ast:Parameters<typeof readPdfAstContentStream>[0]){
    const {model}=ast;
    const reachable=new Set(inspectReachablePdfValues(model));
    for(const {value,objectNumber,generationNumber} of model.objects.values()){
        if(!value||typeof value!=='object'||!reachable.has(value))continue;
        if(isPdfDict(value)&&value.entries.CharProcs!==undefined)return true;
        if(!isPdfStream(value)||pdfNameValue(value.dict.entries.Subtype)!=='Form'&&value.dict.entries.PatternType===undefined)continue;
        const source=readPdfAstContentStream(ast,{kind:'ref',objectNumber,generationNumber});
        if(!source||source.opaque||source.trailingOperandCount||source.nodes.some(node=>
            !node.supported||node.operandError||pdfNameValue(node.operands[0])==='OC'))return true;
    }
    return false;
}

export function cleanPolicy(model:Model, values:ReturnType<typeof inspectReachablePdfValues>, selected:ReadonlySet<string>, removed:Set<PdfValue | undefined>){
    const state=inspectCleanScope(model,values);
    const {fields,notes,scripts,hidden,names,form,counts}=state;
    const edits=new Map<Dictionary,Dictionary>();
    const dropKeys=(d:Dictionary,keys:string[])=>{
        const entries={...(edits.get(d)??d).entries};
        for(const key of keys)delete entries[key];
        edits.set(d,{...d,entries});
    };
    const privateValues=new Set<PdfValue>();
    function protect(value:PdfValue | undefined){
        const v=model.resolve(value);
        if(v&&typeof v==='object')privateValues.add(v);
    }
    if(selected.has('hiddenLayers')) for(const layer of hidden)removed.add(layer);
    if(selected.has('discussion')){
        for(const note of notes){
            removed.add(note);
            for(const key of ['Contents','RC','T','Subj','AP'])protect(note.entries[key]);
        }
    }
    if(selected.has('javascript')){
        if(form?.entries.XFA!==undefined)throw new Error('无法核实 XFA 中的脚本，未生成副本。');
        if(names?.entries.JavaScript!==undefined) {
            protect(names.entries.JavaScript);
            dropKeys(names,['JavaScript']);
        }
        for(const d of scripts){
            if(pdfNameValue(model.resolve(d.entries.S))!=='JavaScript')throw new Error('不支持此脚本容器，未生成副本。');
            protect(d.entries.JS);
            removed.add(d);
        }
    }
    if(selected.has('formValues')){
        if(state.invalidField||form?.entries.XFA!==undefined)throw new Error('无法核实动态或不完整的表单，未生成副本。');
        for(const field of fields){
            for(const key of fieldKeys)if(key!=='AS')protect(field.entries[key]);
            dropKeys(field,fieldKeys);
        }
        if(form){
            dropKeys(form,['NeedAppearances']);
            const edit=edits.get(form);
            if(edit)edit.entries.NeedAppearances=true;
        }
    }
    // Values and appearances may have another incoming edge. Abort instead of
    // discarding an unrelated field or leaving a second copy of the old value.
    for(const d of [...privateValues])if(isPdfDict(d)){
        for(const key of ['N','R','D']){
            const target=model.resolve(d.entries[key]);
            protect(target);
            if(isPdfDict(target)) for(const ref of Object.values(target.entries))protect(ref);
        }
    }
    return {counts,project(value:PdfValue){
        if(privateValues.has(value))throw new Error('要清理的数据仍被其他对象引用，未生成副本。');
        return isPdfDict(value) ? edits.get(value) : undefined;
    }};
}
