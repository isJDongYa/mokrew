// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfPageSelection.mjs
export const DEFAULT_PDF_DOCUMENT_PAGE_LIMIT = 25;
export function normalizePdfPageOffset(value) {
    return Number.isFinite(value) ? Math.max(0, Math.floor(value ?? 0)) : 0;
}
export function normalizePdfPageLimit(value) {
    return Number.isFinite(value)
        ? Math.max(0, Math.floor(value ?? DEFAULT_PDF_DOCUMENT_PAGE_LIMIT))
        : DEFAULT_PDF_DOCUMENT_PAGE_LIMIT;
}
export function selectPdfPageWindow(pages, pageOffset, pageLimit) {
    return pages.slice(pageOffset, pageOffset + pageLimit);
}
