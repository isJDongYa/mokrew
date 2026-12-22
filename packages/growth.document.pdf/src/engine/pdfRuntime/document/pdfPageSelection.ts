export const DEFAULT_PDF_DOCUMENT_PAGE_LIMIT = 25;
export function normalizePdfPageOffset(value: number | undefined): number {
    return Number.isFinite(value) ? Math.max(0, Math.floor(value ?? 0)) : 0;
}
export function normalizePdfPageLimit(value: number | undefined): number {
    return Number.isFinite(value)
        ? Math.max(0, Math.floor(value ?? DEFAULT_PDF_DOCUMENT_PAGE_LIMIT))
        : DEFAULT_PDF_DOCUMENT_PAGE_LIMIT;
}
export function selectPdfPageWindow<T>(pages: T[], pageOffset: number, pageLimit: number): T[] {
    return pages.slice(pageOffset, pageOffset + pageLimit);
}
