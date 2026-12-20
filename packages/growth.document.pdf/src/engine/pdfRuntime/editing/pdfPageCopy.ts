import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { applyPdfDocumentAstMutation, type createPdfDocumentAst } from '../document/pdfDocumentAst.js';
import { inspectReachablePdfValues } from '../document/pdfFullRewrite.js';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { previewPdfDocumentAstCommand } from './pdfDocumentSession.js';
import { pdfPageObjectKey, validatePdfPageSelection } from './pdfPageSequence.js';
import { resolvePdfArray } from './pdfSessionMutationValues.js';
import { pdfDict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Ast = ReturnType<typeof createPdfDocumentAst>;
type Field = {id:string; terminal:boolean; widgets?: {pageNumber?:number;ref?:string}[]};
type Ref = {kind:'ref'; objectNumber:number;generationNumber:number};
const keyOf = (ref:Ref) => objectKey(ref.objectNumber,ref.generationNumber);

/** Derive a full-copy AST without making ordinary page deletion less strict. */
export function selectPdfCopyPages(source:Ast, pageNumbers:unknown) {
    const pages=source.model.getPages();
    validatePdfPageSelection(pageNumbers,pages.length);
    const selection=new Set(pageNumbers as number[]);
    const keep={kind:'pdf.keepPages',pageNumbers};
    if (selection.size===pages.length) return previewPdfDocumentAstCommand(source,keep);

    const omitted=new Set<string>();
    const retainedAnnotations=new Set<string>();
    const owned=new Map<string,{ref:Ref;page:string}>();
    for (const page of pages) {
        const key=pdfPageObjectKey(page);
        const retain=selection.has(page.pageNumber);
        if (!retain) omitted.add(key);
        for (const ref of resolvePdfArray(source.model,page.dict.entries.Annots)) {
            if (!isPdfRef(ref)) continue;
            const annotation=keyOf(ref);
            if (retain) retainedAnnotations.add(annotation);
            else owned.set(annotation,{ref,page:key});
        }
    }
    for (const key of owned.keys()) {
        if (retainedAnnotations.has(key)) throw new Error('选中页和未选页共享批注，无法安全抽取。');
    }

    // The field editor also checks dependencies, signatures and calculation order.
    // A field with widgets on both sides cannot be dropped as a whole.
    const fields:Field[]=extractPdfAcroFormFields(source.model);
    const fieldIds:string[]=[];
    for (const field of fields) {
        if (!field.terminal || !field.widgets?.length) continue;
        const excluded=field.widgets.filter(w=>w.ref && owned.has(w.ref.replace(':',' ')));
        if (!excluded.length) continue;
        if (excluded.length!==field.widgets.length) throw new Error('同一字段的控件跨越选中页和未选页，无法安全抽取。');
        fieldIds.push(field.id);
    }
    let draft=fieldIds.length
        ? previewPdfDocumentAstCommand(source,{kind:'pdf.deleteFormFields',fieldIds}) : source;

    // Stop traversal at excluded pages. Never clear a back-pointer from an
    // annotation still accessible via the catalog, a reply or a retained page.
    const reachable=new Set(omitted);
    inspectReachablePdfValues(draft.model,reachable);
    const objects=[];
    for (const [key,{ref,page}] of owned) {
        if (reachable.has(key)) throw new Error('未选页的批注仍被引用，无法安全抽取。');
        const value=draft.model.resolve(ref);
        if (!isPdfDict(value) || !isPdfRef(value.entries.P) || keyOf(value.entries.P)!==page) continue;
        const {P,...entries}=value.entries;
        objects.push({ref,value:pdfDict(entries)});
    }
    if (objects.length) draft=applyPdfDocumentAstMutation(draft,{objects});
    return previewPdfDocumentAstCommand(draft,keep);
}
