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
import { numbers } from '@mokrew/contracts/field-values';
import { extractPdfAcroFormFields } from '../document/pdfAcroformStructure.js';
import { extractPdfNamedDestinations } from '../document/pdfDestinationStructure.js';
import { extractPdfOutline } from '../document/pdfOutlineStructure.js';
import { applyPdfDocumentAstMutation, type createPdfDocumentAst } from '../document/pdfDocumentAst.js';
import { inspectReachablePdfValues } from '../document/pdfFullRewrite.js';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { previewPdfDocumentAstCommand } from './pdfDocumentSession.js';
import { pdfPageObjectKey, validatePdfPageSelection } from './pdfPageSequence.js';
import { resolvePdfArray } from './pdfSessionMutationValues.js';
import { pdfDict } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Ast = ReturnType<typeof createPdfDocumentAst>;
type Ref = {kind:'ref'; objectNumber:number;generationNumber:number};
const keyOf = (ref:Ref) => objectKey(ref.objectNumber,ref.generationNumber);

/** Derive a full-copy AST without making ordinary page deletion less strict. */
export function selectPdfCopyPages(source:Ast, pageNumbers:unknown, omitUnselectedBookmarks=false) {
    const pages=source.model.getPages();
    if(!numbers(pageNumbers))throw new RangeError('请选择有效的页码。');
    validatePdfPageSelection(pageNumbers,pages.length);
    const selection=new Set(pageNumbers);
    const keep={kind:'pdf.keepPages',pageNumbers};
    if (selection.size===pages.length) return previewPdfDocumentAstCommand(source,keep);

    const omitted=new Set<string>();
    const retainedAnnotations=new Set<string>();
    const owned=new Set<string>();
    for (const page of pages) {
        const key=pdfPageObjectKey(page);
        const retain=selection.has(page.pageNumber);
        if (!retain) omitted.add(key);
        for (const ref of resolvePdfArray(source.model,page.dict.entries.Annots)) {
            if (!isPdfRef(ref)) continue;
            const annotation=keyOf(ref);
            if (retain) retainedAnnotations.add(annotation);
            else owned.add(annotation);
        }
    }
    for (const key of owned) {
        if (retainedAnnotations.has(key)) throw new Error('选中页和未选页共享批注，无法安全抽取。');
    }

    // The field editor also checks dependencies, signatures and calculation order.
    // A field with widgets on both sides cannot be dropped as a whole.
    const fields=extractPdfAcroFormFields(source.model);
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

    // The caller must explicitly choose omission in a derived copy. Keep
    // retained bookmarks and their ancestors intact. A retained child below
    // an excluded parent still requires an explicit navigation edit.
    if (omitUnselectedBookmarks===true) {
        type Bookmark={id?:string;pageNumber?:number;items?:Bookmark[]};
        const remove:string[]=[];
        function disposable(item:Bookmark):boolean {
            return !!item.id && !!item.pageNumber && !selection.has(item.pageNumber)
                && (item.items ?? []).every(disposable);
        }
        function visit(items:Bookmark[]) {
            for (const item of items) {
                if (item.id && disposable(item)) remove.push(item.id);
                else if (item.items?.length) visit(item.items);
            }
        }
        visit(extractPdfOutline(draft.model,extractPdfNamedDestinations(draft.model)));
        if (remove.length) draft=previewPdfDocumentAstCommand(draft,{operation:'batch',
            edits:remove.map(outlineId=>({operation:'deleteOutlineItem',outlineId}))});
    }

    // Stop traversal at excluded pages. Never clear a back-pointer from an
    // annotation still accessible via the catalog, a reply or a retained page.
    const reachable=new Set(omitted);
    inspectReachablePdfValues(draft.model,reachable);
    const objects: Array<import('@mokrew/document/pdf/syntax/pdfValues').PdfDocumentMutation['objects'][number]>=[];
    for (const key of owned) {
        if (reachable.has(key)) throw new Error('未选页的批注仍被引用，无法安全抽取。');
    }
    // A link on a discarded page can point into another discarded page.
    // Detach its owner only after checking retained references. Changing just
    // the annotation's P entry would leave Dest live until keepPages runs.
    for (const page of draft.model.getPages()) {
        if (!omitted.has(pdfPageObjectKey(page))) continue;
        const value=draft.model.resolve(page.pageRef);
        if (!isPdfDict(value) || value.entries.Annots===undefined) continue;
        const {Annots,...entries}=value.entries;
        objects.push({ref:page.pageRef,value:pdfDict(entries)});
    }
    if (objects.length) draft=applyPdfDocumentAstMutation(draft,{objects});
    return previewPdfDocumentAstCommand(draft,keep);
}
