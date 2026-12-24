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
import type { PdfImagePixelInfo, PdfImageDimensions, PdfImageEncodingContext } from '../pdfTypes.js';
import type { PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNumberArray as numberArray, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
const SUPPORTED_BITS = new Set([1, 2, 4, 8, 16]);
export function isPdfImageBitsPerComponent(value: number): boolean {
    return Number.isInteger(value) && SUPPORTED_BITS.has(value);
}
export const pdfImageComponentCount = pdfColorComponentCount;
type PdfSampleColorSpace = PdfImagePixelInfo['colorSpace'];
function defaultDecode(colorSpace: PdfSampleColorSpace, bitsPerComponent: number): number[] {
    if (colorSpace.kind === 'Indexed') {
        return [0, 2 ** bitsPerComponent - 1];
    }
    if (colorSpace.kind === 'Lab') {
        return [0, 100, ...colorSpace.range];
    }
    if (colorSpace.kind === 'ICCBased') {
        return colorSpace.range;
    }
    return Array.from({ length: pdfImageComponentCount(colorSpace) }, () => [0, 1]).flat();
}
export function pdfImageDecodeArray(context: PdfImageEncodingContext, stream: PdfStreamValue, colorSpace: PdfSampleColorSpace, jpxBitsPerComponent?: number): number[] {
    // JPXDecode ignores Decode except for stencils, which use a separate image path.
    if (jpxBitsPerComponent!==undefined) return defaultDecode(colorSpace,jpxBitsPerComponent);
    const decode = numberArray(context.resolveValues(stream.dict.entries.Decode));
    const componentLength = pdfImageComponentCount(colorSpace) * 2;
    return decode && decode.length >= componentLength
        ? decode.slice(0, componentLength)
        : defaultDecode(colorSpace, numericValue(context.resolve(stream.dict.entries.BitsPerComponent)) ?? 8);
}
export function pdfImageDimensions(context: PdfImageEncodingContext, stream: PdfStreamValue): PdfImageDimensions | null {
    const read = (key: string) => numericValue(context.resolve(stream.dict.entries[key]));
    const width = read('Width');
    const height = read('Height');
    const bitsPerComponent = read('BitsPerComponent');
    if (typeof width !== 'number'
        || typeof height !== 'number'
        || typeof bitsPerComponent !== 'number'
        || !Number.isInteger(width)
        || !Number.isInteger(height)
        || !Number.isInteger(bitsPerComponent)
        || width <= 0
        || height <= 0
        || !isPdfImageBitsPerComponent(bitsPerComponent)) {
        return null;
    }
    return { width, height, bitsPerComponent };
}
function readPackedBits(data: Buffer, bitOffset: number, bitCount: number): number {
    let value = 0;
    for (let bit = 0; bit < bitCount; bit += 1) {
        const absoluteBit = bitOffset + bit;
        const byte = data[Math.floor(absoluteBit / 8)] ?? 0;
        value = (value << 1) | ((byte >> (7 - (absoluteBit % 8))) & 1);
    }
    return value;
}
function rowStrideBits(width: number, components: number, bitsPerComponent: number): number {
    return Math.ceil((width * components * bitsPerComponent) / 8) * 8;
}
export function readPdfImageRawSamples(data: Buffer, width: number, components: number, bitsPerComponent: number, x: number, y: number): number[] {
    const rowOffset = y * rowStrideBits(width, components, bitsPerComponent);
    const pixelOffset = rowOffset + x * components * bitsPerComponent;
    return Array.from({ length: components }, (_, component) => (readPackedBits(data, pixelOffset + component * bitsPerComponent, bitsPerComponent)));
}
export function decodePdfImageSample(raw: number, bitsPerComponent: number, decode: number[], component: number): number {
    const min = decode[component * 2] ?? 0;
    const max = decode[component * 2 + 1] ?? 1;
    const sampleMax = (2 ** bitsPerComponent) - 1;
    return min + (raw * (max - min)) / sampleMax;
}
