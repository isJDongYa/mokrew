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
import { isList } from '@mokrew/contracts/field-values';
import type { PdfDictValue, PdfIndirectObject, PdfValue } from './valueTypes.js';
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey, } from './pdfValues.js';
export function resolvePdfValue(objects: ReadonlyMap<string, PdfIndirectObject>, value: PdfValue | undefined, depth = 0): PdfValue | undefined {
    if (typeof value === 'undefined') {
        return undefined;
    }
    if (depth > 40) {
        return value;
    }
    if (isPdfRef(value)) {
        const object = objects.get(objectKey(value.objectNumber, value.generationNumber));
        return object ? resolvePdfValue(objects, object.value, depth + 1) : null;
    }
    return value;
}
export function pdfDictValue(objects: ReadonlyMap<string, PdfIndirectObject>, dict: PdfDictValue | null | undefined, key: string) {
    // A null dictionary value is semantically absent. Keep the parsed
    // entries and array positions intact for source inspection and writing.
    if (!dict || !Object.hasOwn(dict.entries, key)) return undefined;
    return resolvePdfValue(objects, dict.entries[key]) ?? undefined;
}
export function pdfBooleanValue(value: unknown) {
    return typeof value === 'boolean' ? value : null;
}
export function pdfNumericValue(value: unknown) {
    return typeof value === 'number' && Number.isFinite(value) ? value : null;
}
export function pdfIntegerValue(value: unknown) {
    return typeof value === 'number' && Number.isInteger(value) ? value : null;
}
export function pdfNameValue(value: unknown) {
    return isPdfName(value) ? value.value : null;
}
export function pdfArrayValue(value: PdfValue | undefined): PdfValue[];
export function pdfArrayValue(value: unknown): unknown[];
export function pdfArrayValue(value: unknown): unknown[] {
    return isList(value) ? value : [];
}
export function pdfDictFromValue(value: unknown) {
    return isPdfDict(value) ? value : null;
}
export function pdfStreamFromValue(value: unknown) {
    return isPdfStream(value) ? value : null;
}
export function pdfNumberArray(value: unknown): number[] | null {
    if (!isList(value)) {
        return null;
    }
    const values = value.filter((entry): entry is number => typeof entry === 'number' && Number.isFinite(entry));
    return values.length === value.length ? values : null;
}
export function pdfNameArray(value: unknown) {
    if (!isList(value)) {
        return null;
    }
    const values = value.filter(isPdfName).map((entry) => entry.value);
    return values.length === value.length ? values : null;
}
