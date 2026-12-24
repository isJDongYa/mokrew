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
import type { PdfImageEncodingContext } from '../pdfTypes.js';
import type { PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { getUnsupportedPdfStreamFilters, } from '../filters/pdfFilters.js';
import { canDecodePdfImagePixels, decodePdfImagePixels, } from './pdfImagePixels.js';
import { encodeOpaqueEightBitPdfImage, } from './pdfImageDirectEncoding.js';
import { resolvePdfImagePixels } from './pdfImagePixelInfo.js';
import { encodePdfPng } from './pdfPng.js';
function isPngEncodableImageStream(context: PdfImageEncodingContext, stream: PdfStreamValue): boolean {
    return canDecodePdfImagePixels(context, stream) && getUnsupportedPdfStreamFilters(stream.dict).length === 0;
}
export function encodePdfImageStreamAsPng(context: PdfImageEncodingContext, stream: PdfStreamValue): Buffer {
    const source=resolvePdfImagePixels(context, stream);
    if (!source) throw new Error('PDF image stream cannot be decoded to pixels');
    const direct = encodeOpaqueEightBitPdfImage(context, stream, source);
    if (direct) {
        return direct;
    }
    const pixels = decodePdfImagePixels(context, stream, source);
    return encodePdfPng(pixels.width, pixels.height, 6, pixels.rgba);
}
export function pdfImageMimeType(context: PdfImageEncodingContext, stream: PdfStreamValue): string {
    return isPngEncodableImageStream(context, stream) ? 'image/png' : 'application/octet-stream';
}
