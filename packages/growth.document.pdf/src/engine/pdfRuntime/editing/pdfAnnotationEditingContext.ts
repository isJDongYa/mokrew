import type { PdfEditParameters, PdfPageModel } from '../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { isPdfDict, isPdfName, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { parseRefSnapshot } from './pdfEditingValidation.js';

export function existingPdfAnnotationContext(model: PdfDocumentModel, page: PdfPageModel, annotationId: string) {
    if (!page || page.blank) throw new Error('PDF annotation does not exist on a newly inserted blank page');
    const identifier = typeof annotationId === 'string' ? annotationId.replace(/^annot:/u, '') : '';
    const annotationRef = parseRefSnapshot(identifier);
    if (!annotationRef) throw new TypeError(`PDF annotation id must identify an indirect object: ${annotationId}`);
    const key = objectKey(annotationRef.objectNumber, annotationRef.generationNumber);
    const resolved = model.resolve(page.dict.entries.Annots);
    const found = Array.isArray(resolved) && resolved.some((value) => isPdfRef(value)
        && objectKey(value.objectNumber, value.generationNumber) === key);
    if (!found) throw new RangeError(`PDF annotation was not found on page ${page.pageNumber ?? ''}: ${annotationId}`);
    const object = model.objects.get(key);
    if (!isPdfDict(object?.value)) throw new Error(`PDF annotation is not an editable indirect dictionary: ${annotationId}`);
    return { key, ref: annotationRef, object };
}

export function writablePdfAnnotationContext(model: PdfDocumentModel, page: Record<string, any>, command: PdfEditParameters) {
    const annotation = existingPdfAnnotationContext(model, page as PdfPageModel, command.annotationId);
    const flags = model.resolve((annotation.object.value! as PdfDictValue).entries.F);
    if ((flags as number) & 64) throw new Error('此 PDF 批注为只读。');
    if ((flags as number) & 128) throw new Error('此 PDF 批注已锁定。');
    if ((flags as number) & 512 && (['text','overlayText','richText'].some(key=>command[key]!==undefined)
        || command.kind==='pdf.setAnnotationFlags' && !(command.flags & 512))) {
        throw new Error('此 PDF 批注的内容已锁定。');
    }
    return annotation;
}

export function validateExistingPdfAnnotationUpdate(model: PdfDocumentModel, page: unknown, command: PdfEditParameters, subtype: string, validate: (command: PdfEditParameters, { update }?: { update?: boolean | undefined; }) => void) {
    const annotation = writablePdfAnnotationContext(model, page as Record<string, unknown>, command);
    if (!isPdfName((annotation.object.value! as PdfDictValue).entries.Subtype)
        || ((annotation.object.value! as PdfDictValue).entries.Subtype as { value?: string }).value !== subtype) {
        throw new Error(`PDF ${subtype} update requires a ${subtype} annotation`);
    }
    validate(command, { update: true });
}
