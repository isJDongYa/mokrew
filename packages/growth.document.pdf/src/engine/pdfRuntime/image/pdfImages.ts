// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/image/pdfImages.mjs
import { pdfBooleanValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodeJpxImageStream } from './pdfImagePixelInfo.js';
function booleanValue(value) {
    return pdfBooleanValue(value) === true;
}
function imageMaskOpaqueBit(decodeValue) {
    const decode = numberArray(decodeValue);
    if (!decode || decode.length < 2) {
        return 0;
    }
    return decode[0] > decode[1] ? 1 : 0;
}
function decodeJpxStencil(image, width, height) {
    const { alphaChannel, components, componentDepths, channelDefinition, maskMode } = image;
    const colorChannel = channelDefinition?.colors[0] ?? 0;
    if (image.width !== width || image.height !== height
        || components - Number(alphaChannel !== undefined) !== 1 || componentDepths[colorChannel] !== 1
        || (maskMode && alphaChannel === undefined)) return null;
    const stride = Math.ceil(width / 8);
    const data = Buffer.alloc(stride * height);
    const alpha = maskMode ? Buffer.alloc(width * height) : undefined;
    for (let row = 0; row < height; row++) {
        for (let column = 0; column < width; column++) {
            const pixel = row * width + column;
            const sample = pixel * components;
            if (image.data[sample + colorChannel] >= 128) {
                data[row * stride + (column >> 3)] |= 1 << (7 - column % 8);
            }
            if (alpha) alpha[pixel] = image.data[sample + alphaChannel];
        }
    }
    return { data, alpha };
}
export function resolvePdfImageMask(context, stream) {
    const read = key => context.resolve(stream.dict.entries[key]);
    if (!booleanValue(read('ImageMask'))) {
        return null;
    }
    const width = numericValue(read('Width'));
    const height = numericValue(read('Height'));
    const bitsPerComponent = numericValue(read('BitsPerComponent')) ?? 1;
    if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width <= 0 || height <= 0 || bitsPerComponent !== 1) {
        return null;
    }
    const jpxImage = decodeJpxImageStream(context, stream);
    const jpxMask = jpxImage && decodeJpxStencil(jpxImage, width, height);
    if (jpxImage && !jpxMask) return null;
    const data = jpxMask ? jpxMask.data : context.decodeStream(stream);
    if (data.length < Math.ceil(width/8)*height) return null;
    return {
        width,
        height,
        opaqueBit: imageMaskOpaqueBit(context.resolveValues(stream.dict.entries.Decode)),
        data,
        ...(jpxMask?.alpha ? {softMask:{width, height, interpolate:read('Interpolate')===true,
            alpha:jpxMask.alpha.toString('base64')}} : {}),
    };
}
