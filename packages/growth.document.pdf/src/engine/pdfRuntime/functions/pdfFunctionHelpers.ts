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
import type { PdfFunctionContext, PdfFunctionDict, PdfFunctionStream } from '../pdfTypes.js';
export function resolvePdfFunctionValue(context: PdfFunctionContext, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined): import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined {
    return typeof value === 'undefined' ? undefined : context.resolveValue(value);
}
export function pdfFunctionDictValue(context: PdfFunctionContext, dict: PdfFunctionDict, key: string) {
    return resolvePdfFunctionValue(context, dict.entries[key]);
}
export function decodePdfFunctionStream(context: PdfFunctionContext, stream: PdfFunctionStream): Buffer {
    return context.decodeStream(stream);
}
export function readPdfSampleBits(data: Buffer, bitOffset: number, bitsPerSample: number): number {
    let value = 0;
    for (let bit = 0; bit < bitsPerSample; bit += 1) {
        const absoluteBit = bitOffset + bit;
        const byte = data[absoluteBit >> 3] ?? 0;
        value = value * 2 + ((byte >> (7 - (absoluteBit & 7))) & 1);
    }
    return value;
}
export function normalizeFunctionDomainOffset(value: number, domain: number[]): number {
    const start = domain[0] ?? 0;
    const end = domain[1] ?? 1;
    if (end === start) {
        return 0;
    }
    return Math.max(0, Math.min(1, (value - start) / (end - start)));
}
export function clampPdfFunctionInputs(inputs: number[], domain: number[]): number[] {
    const inputCount = Math.max(1, Math.floor(domain.length / 2));
    const clamped: number[] = [];
    for (let index = 0; index < inputCount; index += 1) {
        const low = domain[index * 2] ?? 0;
        const high = domain[index * 2 + 1] ?? 1;
        const value = inputs[index] ?? 0;
        clamped.push(Math.max(Math.min(low, high), Math.min(Math.max(low, high), value)));
    }
    return clamped;
}
export function clampPdfFunctionOutputs(values: number[], range: number[]): number[] {
    if (range.length < 2) {
        return values;
    }
    const outputCount = Math.max(1, Math.floor(range.length / 2));
    const selected = values.slice(-outputCount);
    return selected.map((value, index) => {
        const low = range[index * 2] ?? 0;
        const high = range[index * 2 + 1] ?? 1;
        return Math.max(Math.min(low, high), Math.min(Math.max(low, high), value));
    });
}
