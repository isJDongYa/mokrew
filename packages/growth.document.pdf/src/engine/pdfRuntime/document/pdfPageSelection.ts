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
