// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/graphics/pdfTransferFunctions.mjs
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { evaluatePdfFunctionValue, } from '../functions/pdfFunctions.js';
import { pdfNameValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
function sourceSnapshot(value) {
    return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : undefined;
}
function sampledPdfTransferFunction(objects, value, minimum) {
    const context = {
        resolveValue(input) {
            return typeof input === 'undefined' ? undefined : resolvePdfValue(objects, input);
        },
        decodeStream(stream) {
            const pdfStream = stream;
            return decodePdfEmbeddedStreamData(objects,pdfStream);
        },
    };
    const samples = [];
    for (let index = 0; index < 256; index += 1) {
        const output = evaluatePdfFunctionValue(context, value, [index / 255]);
        if (!output) {
            return null;
        }
        const sample = output[0];
        if (!Number.isFinite(sample)) return null;
        samples.push(Math.max(minimum, Math.min(1, sample)));
    }
    return {
        kind: 'lookup',
        samples,
        ...(sourceSnapshot(value) ? { source: sourceSnapshot(value) } : {}),
    };
}
function transferCurve(objects, value, resolved, options) {
    const name = pdfNameValue(resolved);
    if (name === 'Identity') {
        return { kind: 'identity' };
    }
    if (name === 'Default') {
        return options.allowDefault === false ? null : { kind: 'default' };
    }
    if (resolved == null || Array.isArray(resolved)) {
        return null;
    }
    return sampledPdfTransferFunction(objects, value, options.minimum ?? 0);
}

export function resolvePdfTransferFunction(objects, value, options = {}) {
    if (value === undefined) return undefined;
    const resolved = resolvePdfValue(objects,value);
    if (!Array.isArray(resolved)) return transferCurve(objects,value,resolved,options);
    if (resolved.length!==4) return null;
    const components=resolved.map(entry=>transferCurve(objects,entry,resolvePdfValue(objects,entry),options));
    return components.every(Boolean) ? {kind:'component',components} : null;
}
