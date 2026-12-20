// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfAnnotationEditingContext.mjs
import { isPdfDict, isPdfName, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { parseRefSnapshot } from './pdfEditingValidation.js';

export function existingPdfAnnotationContext(model, page, annotationId) {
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

export function writablePdfAnnotationContext(model, page, command) {
    const annotation = existingPdfAnnotationContext(model, page, command.annotationId);
    const flags = model.resolve(annotation.object.value.entries.F);
    if (flags & 64) throw new Error('此 PDF 批注为只读。');
    if (flags & 128) throw new Error('此 PDF 批注已锁定。');
    if (flags & 512 && (['text','overlayText','richText'].some(key=>command[key]!==undefined)
        || command.kind==='pdf.setAnnotationFlags' && !(command.flags & 512))) {
        throw new Error('此 PDF 批注的内容已锁定。');
    }
    return annotation;
}

export function validateExistingPdfAnnotationUpdate(model, page, command, subtype, validate) {
    const annotation = writablePdfAnnotationContext(model, page, command);
    if (!isPdfName(annotation.object.value.entries.Subtype)
        || annotation.object.value.entries.Subtype.value !== subtype) {
        throw new Error(`PDF ${subtype} update requires a ${subtype} annotation`);
    }
    validate(command, { update: true });
}
