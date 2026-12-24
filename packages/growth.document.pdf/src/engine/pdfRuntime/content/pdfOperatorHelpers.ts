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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { isPdfDict, isPdfKeyword, isPdfName, isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
export function pdfLineCapStyle(value: number | null): 'butt' | 'round' | 'square' | null {
    if (value === 0)
        return 'butt';
    if (value === 1)
        return 'round';
    if (value === 2)
        return 'square';
    return null;
}
export function pdfLineJoinStyle(value: number | null): 'miter' | 'round' | 'bevel' | null {
    if (value === 0)
        return 'miter';
    if (value === 1)
        return 'round';
    if (value === 2)
        return 'bevel';
    return null;
}
export type PdfSerializedOperand = number | boolean | string | null | PdfSerializedOperand[] | {stream:true; length:number};
export function serializePdfOperand(value: PdfValue): PdfSerializedOperand {
    if (isPdfName(value))
        return `/${value.value}`;
    if (isPdfRef(value))
        return `${value.objectNumber} ${value.generationNumber} R`;
    if (isPdfKeyword(value))
        return value.value;
    if (Array.isArray(value))
        return value.map(serializePdfOperand);
    if (isPdfDict(value))
        return Object.keys(value.entries);
    if (isPdfStream(value))
        return { stream: true, length: value.data.byteLength };
    return value;
}
export function lastPdfStringOperand(values: PdfValue[]): string {
    for (let index = values.length - 1; index >= 0; index -= 1) {
        const value = values[index];
        if (typeof value === 'string') {
            return value;
        }
    }
    return '';
}
export function lastPdfNumberOperand(values: PdfValue[]): number | null {
    for (let index = values.length - 1; index >= 0; index -= 1) {
        const value = values[index];
        if (typeof value === 'number' && Number.isFinite(value)) {
            return value;
        }
    }
    return null;
}
export function lastPdfNumberOperands(values: PdfValue[], count: 2): [number,number] | null;
export function lastPdfNumberOperands(values: PdfValue[], count: 4): [number,number,number,number] | null;
export function lastPdfNumberOperands(values: PdfValue[], count: 6): [number,number,number,number,number,number] | null;
export function lastPdfNumberOperands(values: PdfValue[], count: number): number[] | null;
export function lastPdfNumberOperands(values: PdfValue[], count: number): number[] | null {
    const numbers = values
        .filter((value):value is number => typeof value === 'number' && Number.isFinite(value))
        .slice(-count);
    return numbers.length === count ? numbers : null;
}
export function clampPdfUnitInterval(value: number): number {
    return Math.min(1, Math.max(0, value));
}
