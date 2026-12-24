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
import type {
  PdfColorContext, PdfFunctionContext, PdfFunctionStream, PdfGradientStopSnapshot, PdfPaintingColorSpace,
} from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { colorFromPdfPaintingSpace, resolvePdfImageColorSpace, resolvePdfPaintingColorSpace, } from '../color/pdfColorspaces.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { evaluatePdfShadingFunctions, pdfFunctionGradientComponentStops, } from '../functions/pdfFunctions.js';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
export function createPdfShadingFunctionContext(objects: Map<string, PdfIndirectObject>): PdfFunctionContext {
    const cache = new WeakMap<PdfFunctionStream,Buffer>();
    return {
        resolveValue(value: PdfValue | undefined) {
            return typeof value === 'undefined' ? undefined : resolvePdfValue(objects, value);
        },
        decodeStream(stream: PdfFunctionStream) {
            let bytes = cache.get(stream);
            if (!bytes) {
                bytes = decodePdfEmbeddedStreamData(objects,stream);
                cache.set(stream, bytes);
            }
            return bytes;
        },
    };
}
export function createPdfShadingColorContext(objects: Map<string, PdfIndirectObject>, environmentBonds: PdfEnvironment | undefined, renderingIntent: string | undefined): PdfColorContext {
    const functionContext = createPdfShadingFunctionContext(objects);
    return {
        ...functionContext,
        ...optionalField('environmentBonds', environmentBonds),
        ...optionalField('proofSpace', environmentBonds?.pdfProofSpace),
        ...optionalField('renderingIntent', renderingIntent),
        evaluateFunction(value: PdfValue | undefined, inputs: number[]) {
            return evaluatePdfShadingFunctions(functionContext, value, inputs);
        },
    };
}
export function pdfShadingGradientStops(objects: Map<string, PdfIndirectObject>, colorSpaceValue: PdfValue | undefined, functionValue: PdfValue, resources: PdfDictValue | null, domain: number[], environmentBonds: PdfEnvironment | undefined, renderingIntent: string | undefined): PdfGradientStopSnapshot[] | null {
    const colorSpace = resolvePdfShadingColorSpace(objects, colorSpaceValue, resources, environmentBonds, renderingIntent);
    if (!colorSpace) {
        return null;
    }
    const context = createPdfShadingColorContext(objects, environmentBonds, renderingIntent);
    return pdfFunctionGradientComponentStops(context, functionValue, domain)
        .map((stop) => ({
        offset: stop.offset,
        color: colorFromPdfPaintingSpace(context, colorSpace, stop.components),
    }));
}
export function resolvePdfShadingColorSpace(objects: Map<string, PdfIndirectObject>, colorSpaceValue: PdfValue | undefined, resources: PdfDictValue | null, environmentBonds: PdfEnvironment | undefined, renderingIntent: string | undefined): PdfPaintingColorSpace | null {
    const colorContext = createPdfShadingColorContext(objects, environmentBonds, renderingIntent);
    return isPdfName(colorSpaceValue)
        ? resolvePdfPaintingColorSpace(colorContext, resources ?? {kind:'dict',entries:{}}, colorSpaceValue.value)
        : resolvePdfImageColorSpace(colorContext, colorSpaceValue);
}
