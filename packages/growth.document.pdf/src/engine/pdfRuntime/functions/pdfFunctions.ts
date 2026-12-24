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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { PdfFunctionComponentStop, PdfFunctionContext, PdfFunctionDict } from '../pdfTypes.js';
import { pdfArrayValue as arrayValue, pdfDictFromValue as dictFromValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, pdfStreamFromValue as streamFromValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { evaluateCalculatorPdfFunction } from './pdfCalculatorFunction.js';
import { clampPdfFunctionInputs, clampPdfFunctionOutputs, normalizeFunctionDomainOffset, pdfFunctionDictValue, resolvePdfFunctionValue, } from './pdfFunctionHelpers.js';
import { evaluateSampledPdfFunction } from './pdfSampledFunction.js';
function evaluateExponentialPdfFunction(dict: PdfFunctionDict, input: number): number[] {
    const c0 = numberArray(dict.entries.C0) ?? [0];
    const c1 = numberArray(dict.entries.C1) ?? [1];
    const exponent = numericValue(dict.entries.N) ?? 1;
    const interpolation = Math.pow(input, exponent);
    const componentCount = Math.max(c0.length, c1.length, 1);
    const values: number[] = [];
    for (let index = 0; index < componentCount; index += 1) {
        const start = c0[index] ?? 0;
        const end = c1[index] ?? 1;
        values.push(start + interpolation * (end - start));
    }
    return values;
}
function evaluateStitchedPdfFunction(context: PdfFunctionContext, dict: PdfFunctionDict, input: number, domain: number[], depth: number): number[] | null {
    const functions = arrayValue(pdfFunctionDictValue(context, dict, 'Functions'));
    const bounds = numberArray(dict.entries.Bounds) ?? [];
    const encode = numberArray(dict.entries.Encode) ?? [];
    if (functions.length === 0 || bounds.length !== functions.length - 1 || encode.length !== functions.length * 2) return null;
    let functionIndex = 0;
    while (functionIndex < bounds.length && input >= itemAt(bounds,functionIndex)) {
        functionIndex += 1;
    }
    const segmentStart = functionIndex === 0 ? domain[0] ?? 0 : bounds[functionIndex - 1] ?? domain[0] ?? 0;
    const segmentEnd = functionIndex === functions.length - 1 ? domain[1] ?? 1 : bounds[functionIndex] ?? domain[1] ?? 1;
    const encodeStart = encode[functionIndex * 2] ?? 0;
    const encodeEnd = encode[functionIndex * 2 + 1] ?? 1;
    const localOffset = normalizeFunctionDomainOffset(input, [segmentStart, segmentEnd]);
    const encodedInput = encodeStart + localOffset * (encodeEnd - encodeStart);
    return evaluatePdfFunctionValue(context, functions[functionIndex], [encodedInput], depth + 1);
}
export function evaluatePdfFunctionValue(context: PdfFunctionContext, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined, inputs: number[], depth = 0): number[] | null {
    if (depth >= 32) return null;
    const resolved = resolvePdfFunctionValue(context, value);
    const stream = streamFromValue(resolved);
    const dict = stream?.dict ?? dictFromValue(resolved);
    if (!dict) {
        return null;
    }
    const functionType = numericValue(dict.entries.FunctionType);
    const domain = numberArray(dict.entries.Domain) ?? [0, 1];
    const clampedInputs = clampPdfFunctionInputs(inputs, domain);
    const input = clampedInputs[0] ?? 0;
    if (functionType === 0 && stream) {
        return evaluateSampledPdfFunction(context, stream, dict, clampedInputs);
    }
    if (functionType === 2 || functionType === 3) {
        const outputs = functionType === 2
            ? evaluateExponentialPdfFunction(dict, input)
            : evaluateStitchedPdfFunction(context, dict, input, domain, depth);
        return outputs?.every(Number.isFinite) ? clampPdfFunctionOutputs(outputs, numberArray(dict.entries.Range) ?? []) : null;
    }
    if (functionType === 4 && stream) {
        return evaluateCalculatorPdfFunction(context, stream, dict, clampedInputs);
    }
    return null;
}
function pdfFunctionDictionary(context: PdfFunctionContext, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined) {
    const resolved = resolvePdfFunctionValue(context, value);
    return streamFromValue(resolved)?.dict ?? dictFromValue(resolved);
}
export function evaluatePdfShadingFunctions(context: PdfFunctionContext, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined, inputs: number[]) {
    const resolved = resolvePdfFunctionValue(context, value);
    if (!isList(resolved)) return evaluatePdfFunctionValue(context, resolved, inputs);
    const channels = resolved.map(component => evaluatePdfFunctionValue(context, component, inputs)?.[0]);
    return channels.length && channels.every((channel):channel is number => typeof channel==='number' && Number.isFinite(channel)) ? channels : null;
}
export function pdfFunctionGradientComponentStops(context: PdfFunctionContext, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined, domain = [0, 1]): PdfFunctionComponentStop[] {
    const resolved = resolvePdfFunctionValue(context, value);
    const functions = isList(resolved) ? resolved : [resolved];
    const [first,last] = domain;
    if(first===undefined || last===undefined)return [];
    if (!Number.isFinite(last-first)) return [];
    if (first===last) {
        const components=evaluatePdfShadingFunctions(context,resolved,[first]);
        return components ? [{offset:0,components},{offset:1,components}] : [];
    }
    // The axis maps its two geometric endpoints to t0 and t1 in that order.
    // Sample in the function's own order so both sides of a stitch survive.
    const reversed=first>last;
    const [start,end]=reversed ? [last,first] : [first,last];
    const breakpoints = new Set([start,end]);
    for (const fn of functions) {
        const dict = pdfFunctionDictionary(context, fn);
        if (!dict) return [];
        if (numericValue(dict.entries.FunctionType) === 3) {
            for (const bound of numberArray(dict.entries.Bounds) ?? []) {
                if (bound > start && bound < end) breakpoints.add(bound);
            }
        }
    }
    const output: PdfFunctionComponentStop[] = [];
    const sorted = [...breakpoints].sort((a,b)=>a-b);
    for (let segment = 0; segment < sorted.length - 1; segment += 1) {
        const left = sorted[segment];
        const right = sorted[segment+1];
        if (left===undefined || right===undefined) return [];
        const steps = Math.max(1, Math.ceil(64 * ((right - left) / (end - start))));
        for (let sample = 0; sample <= steps; sample++) {
            const location = sample===steps ? right : left + (right - left) * (sample / steps);
            const beforeDiscontinuity = sample === steps && segment + 1 < sorted.length - 1;
            const lookup = beforeDiscontinuity ? right - (right - left) * 1e-9 : location;
            const components = evaluatePdfShadingFunctions(context, resolved, [lookup]);
            if (!components) return [];
            const offset=normalizeFunctionDomainOffset(location,[start,end]);
            output.push({ offset:reversed?1-offset:offset, components });
        }
    }
    return (reversed ? output.reverse() : output);
}
