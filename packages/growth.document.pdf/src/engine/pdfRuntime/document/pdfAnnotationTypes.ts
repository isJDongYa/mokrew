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
export const PDF_MARKUP_ANNOTATION_SUBTYPES = Object.freeze([
    'Text', 'FreeText', 'Line', 'Square', 'Circle', 'Polygon', 'PolyLine',
    'Highlight', 'Underline', 'Squiggly', 'StrikeOut', 'Stamp', 'Caret', 'Ink',
    'FileAttachment', 'Sound', 'Redact', 'Projection',
]);

const PDF_MARKUP_ANNOTATION_SUBTYPE_SET = new Set(PDF_MARKUP_ANNOTATION_SUBTYPES);
export const PDF_STANDARD_ANNOTATION_SUBTYPES = Object.freeze([
    ...PDF_MARKUP_ANNOTATION_SUBTYPES, 'Link', 'Popup', 'Movie', 'Widget', 'Screen',
    'PrinterMark', 'TrapNet', 'Watermark', '3D', 'RichMedia',
]);
const PDF_STANDARD_ANNOTATION_SUBTYPE_SET = new Set(PDF_STANDARD_ANNOTATION_SUBTYPES);

export function isStandardPdfAnnotationSubtype(subtype: string) {
    return PDF_STANDARD_ANNOTATION_SUBTYPE_SET.has(subtype);
}

export function pdfAnnotationCanHavePopup(subtype: string) {
    return PDF_MARKUP_ANNOTATION_SUBTYPE_SET.has(subtype);
}
