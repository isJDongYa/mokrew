// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/image/pdfImageEncoding.mjs
import { getUnsupportedPdfStreamFilters, } from '../filters/pdfFilters.js';
import { canDecodePdfImagePixels, decodePdfImagePixels, } from './pdfImagePixels.js';
import { encodeOpaqueEightBitPdfImage, } from './pdfImageDirectEncoding.js';
import { resolvePdfImagePixels } from './pdfImagePixelInfo.js';
import { encodePdfPng } from './pdfPng.js';
function isPngEncodableImageStream(context, stream) {
    return canDecodePdfImagePixels(context, stream) && getUnsupportedPdfStreamFilters(stream.dict).length === 0;
}
export function encodePdfImageStreamAsPng(context, stream) {
    const source=resolvePdfImagePixels(context, stream);
    if (!source) throw new Error('PDF image stream cannot be decoded to pixels');
    const direct = encodeOpaqueEightBitPdfImage(context, stream, source);
    if (direct) {
        return direct;
    }
    const pixels = decodePdfImagePixels(context, stream, source);
    return encodePdfPng(pixels.width, pixels.height, 6, pixels.rgba);
}
export function pdfImageMimeType(context, stream) {
    return isPngEncodableImageStream(context, stream) ? 'image/png' : 'application/octet-stream';
}
