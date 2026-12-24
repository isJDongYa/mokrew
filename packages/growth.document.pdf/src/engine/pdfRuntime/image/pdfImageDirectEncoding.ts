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
import type { PdfImageEncodingContext, PdfResolvedImagePixels } from '../pdfTypes.js';
import type { PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfImagePixels } from './pdfImagePixelInfo.js';
import { pdfImageDecodeArray } from './pdfImageSamples.js';
import { encodePdfPng } from './pdfPng.js';
function arraysEqual(left: readonly number[], right: readonly number[]): boolean {
    return left.length === right.length
        && left.every((value, index) => value === right[index]);
}
export function encodeOpaqueEightBitPdfImage(context: PdfImageEncodingContext, stream: PdfStreamValue, resolved: PdfResolvedImagePixels): Buffer | null {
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
