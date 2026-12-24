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
import type { PdfPreviewTextItemSnapshot } from '../pdfTypes.js';
function sameOptionalNumber(left: number | undefined, right: number | undefined): boolean {
    return left === right || (typeof left === 'number'
        && typeof right === 'number'
        && Math.abs(left - right) <= 0.01);
}
function canMergeTextItems(left: PdfPreviewTextItemSnapshot, right: PdfPreviewTextItemSnapshot): boolean {
    if (left.semanticTag || right.semanticTag || left.actualText !== undefined || right.actualText !== undefined
        || left.compoundGlyphRanges || right.compoundGlyphRanges
        || left.sourceCodes || right.sourceCodes || left.editTarget || right.editTarget
        || left.astSelection || right.astSelection || left.source === 'ocr' || right.source === 'ocr'
        || left.text.length === 0
        || right.text.length === 0
        || left.fontName !== right.fontName
        || !sameOptionalNumber(left.fontSize, right.fontSize)) {
        return false;
    }
    const height = Math.max(left.height, right.height, 1);
    if (Math.abs(left.y - right.y) > Math.max(0.5, height * 0.12)
        || Math.abs(left.height - right.height) > Math.max(0.5, height * 0.15)) {
        return false;
    }
    const gap = right.x - (left.x + left.width);
    return gap >= -height * 0.3 && gap <= height * 1.5;
}
/**
 * Coalesces fine-grained PDF text extraction runs into a much smaller selection
 * layer. Canvas glyph painting remains authoritative for visible output.
 */
export function mergePdfPreviewTextItems(items: PdfPreviewTextItemSnapshot[]): PdfPreviewTextItemSnapshot[] {
    const merged: PdfPreviewTextItemSnapshot[] = [];
    for (const item of items) {
        const previous = merged[merged.length - 1];
        if (!previous || !canMergeTextItems(previous, item)) {
            merged.push({ ...item });
            continue;
        }
        const right = Math.max(previous.x + previous.width, item.x + item.width);
        previous.text += item.text;
        previous.width = right - previous.x;
        previous.height = Math.max(previous.height, item.height);
    }
    return merged;
}
