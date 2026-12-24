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
import type { PdfCcittDecodeParams } from '../../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { isPdfDict, } from '@mokrew/document/pdf/syntax/pdfValues';
function numericParam(dict: PdfDictValue, key: string, fallback: number): number {
    const value = dict.entries[key];
    return typeof value === 'number' && Number.isFinite(value) ? value : fallback;
}
function booleanParam(dict: PdfDictValue, key: string, fallback: boolean): boolean {
    const value = dict.entries[key];
    return typeof value === 'boolean' ? value : fallback;
}
export function decodePdfCcittParams(dict: PdfDictValue): PdfCcittDecodeParams {
    const raw = dict.entries.DecodeParms ?? dict.entries.DP;
    const params = Array.isArray(raw) ? raw[0] : raw;
    const paramsDict = isPdfDict(params) ? params : { kind: 'dict' as const, entries: {} };
    return {
        columns: Math.max(1, Math.floor(numericParam(paramsDict, 'Columns', 1728))),
        rows: Math.max(0, Math.floor(numericParam(paramsDict, 'Rows', 0))),
        k: Math.floor(numericParam(paramsDict, 'K', 0)),
        blackIs1: booleanParam(paramsDict, 'BlackIs1', false),
        encodedByteAlign: booleanParam(paramsDict, 'EncodedByteAlign', false),
        endOfLine: booleanParam(paramsDict, 'EndOfLine', false),
        endOfBlock: booleanParam(paramsDict, 'EndOfBlock', true),
        // Keep the historical end-of-data fallback for senders that omit this key.
        requiresEndOfBlock: paramsDict.entries.EndOfBlock === true,
        damagedRowsBeforeError: Math.max(0, Math.floor(numericParam(paramsDict, 'DamagedRowsBeforeError', 0))),
    };
}
