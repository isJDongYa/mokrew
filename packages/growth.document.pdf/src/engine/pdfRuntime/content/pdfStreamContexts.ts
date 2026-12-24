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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfColorContext, PdfFunctionContext, PdfFunctionStream, PdfImageEncodingContext } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfEmbeddedStreamData, pdfStreamStorageDictionary } from '../filters/pdfEmbeddedStreamData.js';
import { evaluatePdfFunctionValue, } from '../functions/pdfFunctions.js';
import { resolvePdfValue as resolveValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
export function decodePdfStream(stream: PdfStreamValue, objects: Map<string, PdfIndirectObject> | undefined = undefined): Buffer {
    return decodePdfEmbeddedStreamData(objects, stream);
}
export function createPdfFunctionContext(objects: Map<string, PdfIndirectObject>): PdfFunctionContext {
    return {
        resolveValue(value: PdfValue | undefined) {
            return typeof value === 'undefined' ? undefined : resolveValue(objects, value);
        },
        decodeStream(stream: PdfFunctionStream) {
            return decodePdfStream(stream, objects);
        },
    };
}
export function createPdfColorContext(objects: Map<string, PdfIndirectObject>, environmentBonds?: PdfEnvironment | undefined, renderingIntent?: string): PdfColorContext {
    const functionContext = createPdfFunctionContext(objects);
    return {
        ...functionContext,
        ...optionalField('environmentBonds', environmentBonds),
        ...optionalField('renderingIntent', renderingIntent),
        ...optionalField('proofSpace', environmentBonds?.pdfProofSpace),
        decodeStream(stream: PdfFunctionStream) {
            return decodePdfStream(stream, objects);
        },
        evaluateFunction(value: PdfValue | undefined, inputs: number[]) {
            return evaluatePdfFunctionValue(functionContext, value, inputs);
        },
    };
}
export function createPdfImageEncodingContext(objects: Map<string, PdfIndirectObject>, environmentBonds?: PdfEnvironment | undefined, resources?: PdfDictValue): PdfImageEncodingContext {
    const resolve = (value: PdfValue | undefined) => value === undefined ? undefined : resolveValue(objects, value);
    const resolveValues = (value: PdfValue | undefined) => {
        const direct = resolve(value);
        return Array.isArray(direct) ? direct.map(item => resolve(item) ?? null) : direct;
    };
    const imageFilters = (dict: PdfDictValue) => resolveValues(pdfStreamStorageDictionary(dict).entries.Filter);
    const decodeStream = (stream: PdfFunctionStream, options?: {withoutLastFilter?: boolean}) =>
        decodePdfEmbeddedStreamData(objects, stream, options);
    return { objects, ...optionalField('resources', resources), resolve, resolveValues, imageFilters, decodeStream, colorContext: createPdfColorContext(objects,environmentBonds) };
}
