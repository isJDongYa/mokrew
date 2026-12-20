// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/graphics/pdfShadingColors.mjs
import { colorFromPdfPaintingSpace, resolvePdfImageColorSpace, resolvePdfPaintingColorSpace, } from '../color/pdfColorspaces.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { evaluatePdfShadingFunctions, pdfFunctionGradientComponentStops, } from '../functions/pdfFunctions.js';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
export function createPdfShadingFunctionContext(objects) {
    const cache = new WeakMap();
    return {
        resolveValue(value) {
            return typeof value === 'undefined' ? undefined : resolvePdfValue(objects, value);
        },
        decodeStream(stream) {
            let bytes = cache.get(stream);
            if (!bytes) {
                bytes = decodePdfEmbeddedStreamData(objects,stream);
                cache.set(stream, bytes);
            }
            return bytes;
        },
    };
}
export function createPdfShadingColorContext(objects, environmentBonds, renderingIntent) {
    const functionContext = createPdfShadingFunctionContext(objects);
    return {
        ...functionContext,
        environmentBonds,
        proofSpace:environmentBonds?.pdfProofSpace,
        renderingIntent,
        evaluateFunction(value, inputs) {
            return evaluatePdfShadingFunctions(functionContext, value, inputs);
        },
    };
}
export function pdfShadingGradientStops(objects, colorSpaceValue, functionValue, resources, domain, environmentBonds, renderingIntent) {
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
export function resolvePdfShadingColorSpace(objects, colorSpaceValue, resources, environmentBonds, renderingIntent) {
    const colorContext = createPdfShadingColorContext(objects, environmentBonds, renderingIntent);
    return isPdfName(colorSpaceValue)
        ? resolvePdfPaintingColorSpace(colorContext, resources, colorSpaceValue.value)
        : resolvePdfImageColorSpace(colorContext, colorSpaceValue);
}
