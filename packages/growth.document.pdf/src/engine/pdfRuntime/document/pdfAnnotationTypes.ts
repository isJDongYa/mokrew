// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfAnnotationTypes.mjs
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

export function isStandardPdfAnnotationSubtype(subtype) {
    return PDF_STANDARD_ANNOTATION_SUBTYPE_SET.has(subtype);
}

export function pdfAnnotationCanHavePopup(subtype) {
    return PDF_MARKUP_ANNOTATION_SUBTYPE_SET.has(subtype);
}
