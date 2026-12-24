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
import type { PdfDecodedImagePixels, PdfImageEncodingContext } from '../pdfTypes.js';
import type { PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { colorFromPdfPaintingSpace } from '../color/pdfColorspaces.js';
import { indexedBaseColorComponents } from '../color/pdfColorConversion.js';
import { pdfNameValue as nameValue, pdfNumberArray as numberArray, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfImageSample, pdfImageComponentCount, pdfImageDecodeArray, readPdfImageRawSamples, } from './pdfImageSamples.js';
import { pdfImageAlphaMask, pdfImageSamplesAreColorKeyed, } from './pdfImageAlpha.js';
import { resolvePdfImagePixelInfo, resolvePdfImagePixels, } from './pdfImagePixelInfo.js';
export { resolvePdfImagePixelInfo, } from './pdfImagePixelInfo.js';
function clampByte(value: number): number {
    return Math.max(0, Math.min(255, Math.round(value)));
}
function clampUnit(value: number): number {
    return Math.max(0, Math.min(1, value));
}
export function canDecodePdfImagePixels(context: PdfImageEncodingContext, stream: PdfStreamValue): boolean {
    return Boolean(resolvePdfImagePixelInfo(context, stream));
}
export function decodePdfImagePixels(context: PdfImageEncodingContext, stream: PdfStreamValue, resolved = resolvePdfImagePixels(context, stream)): PdfDecodedImagePixels {
    if (!resolved) {
        throw new Error('PDF image stream cannot be decoded to pixels');
    }
    const { width, height, bitsPerComponent, colorSpace, data, jpx } = resolved;
    const components = pdfImageComponentCount(colorSpace);
    const sampleComponents = jpx?.components ?? components;
    const embeddedMask=Boolean(jpx?.maskMode);
    const decode = pdfImageDecodeArray(context, stream, colorSpace,jpx ? bitsPerComponent : undefined);
    const alpha = embeddedMask ? null : pdfImageAlphaMask(context, stream, width, height);
    // A subsidiary soft mask takes precedence over both forms of /Mask.
    const colorKeyMask = embeddedMask || alpha ? null : numberArray(context.resolveValues(stream.dict.entries.Mask));
    const colorChannels=jpx?.colorChannels ?? Array.from({length:sampleComponents},(_,index)=>index).filter(index=>index!==jpx?.alphaChannel);
    const matteSpace = colorSpace.kind === 'Indexed' ? (colorSpace).baseSpace : colorSpace;
    const matte = matteSpace && alpha && 'matte' in alpha && alpha.matte?.length === pdfImageComponentCount(matteSpace) ? alpha.matte : null;
    const renderingIntent = nameValue(context.resolve(stream.dict.entries.Intent)) ?? context.colorContext.renderingIntent;
    const colorContext = { ...context.colorContext, ...optionalField('renderingIntent', renderingIntent) };
    const rgba = Buffer.alloc(width * height * 4);
    for (let y = 0; y < height; y += 1) {
        for (let x = 0; x < width; x += 1) {
            const pixel = y * width + x;
            const rawSamples = readPdfImageRawSamples(data, width, sampleComponents, bitsPerComponent, x, y);
            const colorSamples = colorChannels.map((channel: number)=>rawSamples[channel] ?? 0);
            const opacity = (alpha)?.opacityAt(x, y) ?? (embeddedMask && jpx?.alphaChannel!==undefined
                ? clampUnit(decodePdfImageSample(rawSamples[jpx.alphaChannel] ?? 0, bitsPerComponent, [0, 1], 0))
                : 1);
            // Convert associated JPEG 2000 samples back to straight colour before PNG applies opacity.
            const sampleMax=(2**bitsPerComponent)-1;
            const decodedSamples = colorSamples.map((sample: number, component: number) => {
                const straight=jpx?.maskMode===2 ? opacity===0 ? 0 : Math.min(sampleMax,sample/opacity) : sample;
                return decodePdfImageSample(straight, bitsPerComponent, decode, component);
            });
            let rgb: number[];
            if (!matte) {
                rgb = colorFromPdfPaintingSpace(colorContext, colorSpace, decodedSamples);
            } else if (opacity === 0) {
                rgb = [0, 0, 0];
            } else {
                // ISO 32000-1 §11.6.5.3 inverts the matte blend in the parent colour space before RGB conversion.
                const blend = colorSpace.kind === 'Indexed' ? indexedBaseColorComponents(colorSpace, decodedSamples[0] ?? 0) : decodedSamples;
                const unblended = blend.map((sample: number, index: number) => (matte[index] ?? 0) + (sample - (matte[index] ?? 0)) / opacity);
                rgb = colorFromPdfPaintingSpace(colorContext, matteSpace, unblended);
            }
            const [red=0, green=0, blue=0] = rgb
                .map(component => clampByte(component * 255));
            const offset = pixel * 4;
            rgba[offset] = red;
            rgba[offset + 1] = green;
            rgba[offset + 2] = blue;
            rgba[offset + 3] = pdfImageSamplesAreColorKeyed(colorSamples, colorKeyMask)
                ? 0
                : clampByte(opacity * 255);
        }
    }
    return { width, height, rgba };
}
