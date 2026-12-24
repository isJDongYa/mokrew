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
import { isObject } from '@mokrew/contracts/field-values';
import type { PdfDictValue, PdfKeywordValue, PdfNameValue, PdfRefValue, PdfStreamValue } from './valueTypes.js';
export type * from './valueTypes.js';
export type * from '../../canvas/renderTypes.js';
export function objectKey(objectNumber: number | undefined, generationNumber: number | undefined) {
    return `${objectNumber} ${generationNumber}`;
}
export function isPdfName(value: unknown): value is PdfNameValue {
    return Boolean(isObject(value)
        && value.kind === 'name'
        && typeof value.value === 'string');
}
export function isPdfRef(value: unknown): value is PdfRefValue {
    return Boolean(isObject(value)
        && value.kind === 'ref'
        && typeof value.objectNumber === 'number'
        && typeof value.generationNumber === 'number');
}
export function isPdfKeyword(value: unknown): value is PdfKeywordValue {
    return Boolean(isObject(value)
        && value.kind === 'keyword'
        && typeof value.value === 'string');
}
export function isPdfDict(value: unknown): value is PdfDictValue {
    return Boolean(isObject(value)
        && value.kind === 'dict'
        && isObject(value.entries));
}
const immutableStreamData = new WeakSet<object>();
export function markPdfStreamDataFrozen(value: PdfStreamValue) {
    immutableStreamData.add(value);
}
export function isPdfStream(value: unknown): value is PdfStreamValue {
    return Boolean(isObject(value)
        && value.kind === 'stream'
        && isPdfDict(value.dict)
        && (immutableStreamData.has(value) || Buffer.isBuffer(value.data)));
}
