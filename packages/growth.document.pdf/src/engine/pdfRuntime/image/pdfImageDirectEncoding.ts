// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/image/pdfImageDirectEncoding.mjs
import { resolvePdfImagePixels } from './pdfImagePixelInfo.js';
import { pdfImageDecodeArray } from './pdfImageSamples.js';
import { encodePdfPng } from './pdfPng.js';
function arraysEqual(left, right) {
    return left.length === right.length
        && left.every((value, index) => value === right[index]);
}
export function encodeOpaqueEightBitPdfImage(context, stream, resolved) {
    if (stream.dict.entries.Mask !== undefined
        || stream.dict.entries.SMask !== undefined) {
        return null;
    }
    const pixels = resolved ?? resolvePdfImagePixels(context, stream);
    if (!pixels
        || pixels.bitsPerComponent !== 8 || pixels.jpx?.alphaChannel!==undefined
        || (pixels.colorSpace.kind !== 'DeviceRGB'
            && pixels.colorSpace.kind !== 'DeviceGray')) {
        return null;
    }
    const channels = pixels.colorSpace.kind === 'DeviceRGB' ? 3 : 1;
    const defaultDecode = Array.from({ length: channels }, () => [0, 1]).flat();
    if (!arraysEqual(pdfImageDecodeArray(context, stream, pixels.colorSpace,pixels.jpx ? pixels.bitsPerComponent : undefined), defaultDecode)) {
        return null;
    }
    const byteLength = pixels.width * pixels.height * channels;
    if (pixels.data.byteLength < byteLength) {
        return null;
    }
    return encodePdfPng(pixels.width, pixels.height, channels === 3 ? 2 : 0, pixels.data.subarray(0, byteLength));
}
