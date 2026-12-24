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
import { pdfNumberArray as numberArray, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { clampPdfFunctionOutputs, decodePdfFunctionStream, normalizeFunctionDomainOffset, readPdfSampleBits, } from './pdfFunctionHelpers.js';
export function evaluateSampledPdfFunction(context: PdfFunctionContext, stream: PdfFunctionStream, dict: PdfFunctionDict, inputs: number[]): number[] | null {
    const bitsPerSample = numericValue(dict.entries.BitsPerSample) ?? 8;
    if (![1, 2, 4, 8, 12, 16, 24, 32].includes(bitsPerSample)) {
        return null;
    }
    const size = numberArray(dict.entries.Size) ?? [];
    if (size.length === 0 || size.length > 12 || size.some((entry) => !Number.isSafeInteger(entry) || entry <= 0)) {
        return null;
    }
    const inputCount = size.length;
    const domain = numberArray(dict.entries.Domain) ?? size.flatMap(() => [0, 1]);
    const range = numberArray(dict.entries.Range) ?? [0, 1];
    const encode = numberArray(dict.entries.Encode) ?? size.flatMap((entry) => [0, entry - 1]);
    const decode = numberArray(dict.entries.Decode) ?? range;
    const outputComponents = Math.max(1, Math.floor(range.length / 2));
    const decoded = decodePdfFunctionStream(context, stream);
    const maxSampleValue = (2 ** bitsPerSample) - 1;
    const positions = size.map((sampleCount, index) => {
        const input = inputs[index] ?? 0;
        const domainPair = [domain[index * 2] ?? 0, domain[index * 2 + 1] ?? 1];
        const offset = normalizeFunctionDomainOffset(input, domainPair);
        const encoded = (encode[index * 2] ?? 0) + offset * ((encode[index * 2 + 1] ?? sampleCount - 1) - (encode[index * 2] ?? 0));
        const position = Math.max(0, Math.min(sampleCount - 1, encoded));
        return {
            lower: Math.floor(position),
            upper: Math.ceil(position),
            ratio: position - Math.floor(position),
        };
    });
    const strides: number[] = [];
    let stride = 1;
    for (let index = 0; index < inputCount; index += 1) {
        strides.push(stride);
        stride *= size[index] ?? 1;
    }
    if (!Number.isSafeInteger(stride) || stride * outputComponents * bitsPerSample > decoded.length * 8) return null;
    const readComponent = (indices: number[], component: number) => {
        const sampleIndex = indices.reduce((sum, index, dimension) => sum + index * (strides[dimension] ?? 1), 0);
        const sampleOffset = (sampleIndex * outputComponents + component) * bitsPerSample;
        const raw = readPdfSampleBits(decoded, sampleOffset, bitsPerSample);
        const decodeMin = decode[component * 2] ?? range[component * 2] ?? 0;
        const decodeMax = decode[component * 2 + 1] ?? range[component * 2 + 1] ?? 1;
        return decodeMin + (raw / maxSampleValue) * (decodeMax - decodeMin);
    };
    const result = Array.from({ length: outputComponents }, () => 0);
    const cornerCount = 2 ** inputCount;
    for (let corner = 0; corner < cornerCount; corner += 1) {
        const indices: number[] = [];
        let weight = 1;
        for (let dimension = 0; dimension < inputCount; dimension += 1) {
            const useUpper = ((corner >> dimension) & 1) === 1;
            const position = positions[dimension] ?? { lower: 0, upper: 0, ratio: 0 };
            indices.push(useUpper ? position.upper : position.lower);
            weight *= useUpper ? position.ratio : 1 - position.ratio;
        }
        if (weight === 0) continue;
        for (let component = 0; component < outputComponents; component += 1) {
            result[component] = (result[component] ?? 0) + readComponent(indices, component) * weight;
        }
    }
    return clampPdfFunctionOutputs(result, range);
}
