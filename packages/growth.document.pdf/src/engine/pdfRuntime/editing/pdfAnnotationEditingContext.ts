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
import type { PdfPageModel } from '../pdfTypes.js';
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
    return { key, ref: annotationRef, object, entries: object.value.entries };
}

type AnnotationEdit = {
    annotationId: string;
    kind?: string;
    flags?: number;
    text?: string | null;
    overlayText?: string | null;
    richText?: string | null;
};

export function writablePdfAnnotationContext(model: PdfDocumentModel, page: PdfPageModel, command: AnnotationEdit) {
    const annotation = existingPdfAnnotationContext(model, page, command.annotationId);
    const rawFlags = model.resolve(annotation.entries.F);
    const flags = typeof rawFlags === 'number' ? rawFlags : 0;
    if (flags & 64) throw new Error('此 PDF 批注为只读。');
    if (flags & 128) throw new Error('此 PDF 批注已锁定。');
    if (flags & 512 && (command.text!==undefined || command.overlayText!==undefined || command.richText!==undefined
        || command.kind==='pdf.setAnnotationFlags' && !((command.flags ?? 0) & 512))) {
        throw new Error('此 PDF 批注的内容已锁定。');
    }
    return annotation;
}

export function validateExistingPdfAnnotationUpdate<T extends AnnotationEdit>(model: PdfDocumentModel, page: PdfPageModel, command: T, subtype: string, validate: (command: T, options?: { update?: boolean }) => void) {
    const annotation = writablePdfAnnotationContext(model, page, command);
    const actual = annotation.entries.Subtype;
    if (!isPdfName(actual) || actual.value !== subtype) {
        throw new Error(`PDF ${subtype} update requires a ${subtype} annotation`);
    }
    validate(command, { update: true });
}
