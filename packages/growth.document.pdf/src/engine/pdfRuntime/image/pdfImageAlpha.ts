// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/image/pdfImageAlpha.mjs
import { resolvePdfImageColorSpace } from '../color/pdfColorspaces.js';
import { pdfDictValue as dictValue, pdfNumberArray as numberArray, pdfStreamFromValue as streamFromValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { resolvePdfImageMask } from './pdfImages.js';
import { decodePdfImageSample, pdfImageDecodeArray, pdfImageDimensions, readPdfImageRawSamples, } from './pdfImageSamples.js';
function clampUnit(value) {
    return Math.max(0, Math.min(1, value));
}
function maskCoordinate(targetCoordinate, targetSize, maskSize) {
    return Math.min(maskSize - 1, Math.floor((targetCoordinate * maskSize) / targetSize));
}
function graySoftMask(context,stream,maxPixels=Infinity) {
    const mask = streamFromValue(dictValue(context.objects, stream.dict, 'SMask'));
    if (!mask)
        return null;
    const dimensions = pdfImageDimensions(context, mask);
    const colorSpace = resolvePdfImageColorSpace(context.colorContext, mask.dict.entries.ColorSpace);
    if (!dimensions || dimensions.width*dimensions.height>maxPixels || colorSpace?.kind !== 'DeviceGray') {
        return null;
    }
    const data = context.decodeStream(mask);
    const stride=Math.ceil(dimensions.width*dimensions.bitsPerComponent/8);
    if (maxPixels!==Infinity && data.length<stride*dimensions.height) return null;
    const decode = pdfImageDecodeArray(context, mask, colorSpace);
    const opacityAt=(column,row)=>{
        const raw=readPdfImageRawSamples(data,dimensions.width,1,dimensions.bitsPerComponent,column,row)[0] ?? 0;
        return clampUnit(decodePdfImageSample(raw,dimensions.bitsPerComponent,decode,0));
    };
    return {...dimensions,opacityAt,matte:numberArray(context.resolveValues(mask.dict.entries.Matte)),
        interpolate:context.resolve(mask.dict.entries.Interpolate)===true};
}

function softMaskAlpha(context,stream,width,height) {
    const mask=graySoftMask(context,stream);
    if (!mask) return null;
    const opacityAt=(x,y)=>mask.opacityAt(maskCoordinate(x,width,mask.width),maskCoordinate(y,height,mask.height));
    const matte=mask.width===width && mask.height===height ? mask.matte : null;
    return {opacityAt,matte};
}

export function pdfStencilSoftMask(context,stream) {
    let mask;
    try {
        mask=graySoftMask(context,stream,16_777_216);
    } catch {
        return undefined;
    }
    if (!mask) return undefined;
    const alpha=Buffer.alloc(mask.width*mask.height);
    for (let row=0;row<mask.height;row++) {
        for (let column=0;column<mask.width;column++) {
            alpha[row*mask.width+column]=Math.round(mask.opacityAt(column,row)*255);
        }
    }
    return {width:mask.width,height:mask.height,interpolate:mask.interpolate,alpha:alpha.toString('base64')};
}
function explicitMaskAlpha(context, stream, width, height) {
    const mask = streamFromValue(dictValue(context.objects, stream.dict, 'Mask'));
    if (!mask)
        return null;
    const imageMask = resolvePdfImageMask(context, mask);
    if (!imageMask) {
        return null;
    }
    function opacityAt(x, y) {
        const maskY = maskCoordinate(y, height, imageMask.height);
        const maskX = maskCoordinate(x, width, imageMask.width);
        const raw = readPdfImageRawSamples(imageMask.data, imageMask.width, 1, 1, maskX, maskY)[0] ?? 0;
        return raw === imageMask.opaqueBit ? 1 : 0;
    }
    return { opacityAt };
}
export function pdfImageAlphaMask(context, stream, width, height) {
    return softMaskAlpha(context, stream, width, height) ?? explicitMaskAlpha(context, stream, width, height);
}
export function pdfImageSamplesAreColorKeyed(rawSamples, mask) {
    return Boolean(mask && mask.length >= rawSamples.length * 2 && rawSamples.every((sample, index) => (sample >= (mask[index * 2] ?? 0) && sample <= (mask[index * 2 + 1] ?? -1))));
}
