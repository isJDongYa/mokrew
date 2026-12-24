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
import type { PdfDictValue, PdfNameValue, PdfValue } from '../syntax/valueTypes.js';

interface LabelRange {
    pageIndex: number;
    style?: string | null;
    prefix?: string;
    start: number;
}
interface LabelFactory {
    dict(entries: Record<string, PdfValue>): PdfDictValue;
    name(value: string): PdfNameValue;
}

export function pdfPageLabelNumberTree(ranges: readonly LabelRange[], { dict, name }: LabelFactory) {
    return dict({
        Nums: ranges.flatMap((range) => {
            const entries: Record<string, PdfValue> = { Type: name('PageLabel') };
            if (range.style) entries.S = name(range.style);
            if (range.prefix !== undefined) entries.P = range.prefix;
            if (range.start !== 1) entries.St = range.start;
            return [range.pageIndex, dict(entries)];
        }),
    });
}
