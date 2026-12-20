// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/image/pdfImagePixelInfo.mjs
import { resolvePdfImageColorSpace, resolvePdfPaintingColorSpace } from '../color/pdfColorspaces.js';
import { pdfColorComponentCount } from '../color/pdfColorComponents.js';
import { decodePdfJpxImage } from '../codec/pdfJpx.js';
import { canonicalPdfStreamFilterName, getPdfStreamFilters, } from '../filters/pdfFilters.js';
import { isPdfName } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfImageDimensions } from './pdfImageSamples.js';
function imageColorSpaceForComponentCount(components) {
    if (components === 1)
        return { kind: 'DeviceGray' };
    if (components === 3)
        return { kind: 'DeviceRGB' };
    if (components === 4)
        return { kind: 'DeviceCMYK' };
    return null;
}
export function pdfImageFilters(context, stream) {
    return getPdfStreamFilters({ entries:{ Filter:context.imageFilters(stream.dict) } });
}
export function decodeJpxImageStream(context, stream) {
    const filters = pdfImageFilters(context, stream);
    if (canonicalPdfStreamFilterName(filters.at(-1)) !== 'JPXDecode') {
        return null;
    }
    const bytes = context.decodeStream(stream,{withoutLastFilter:true});
    const image = decodePdfJpxImage(bytes);
    const alpha = context.resolve(stream.dict.entries.SMaskInData);
    const maskMode=alpha===1 || alpha===2 ? alpha : 0;
    const alphaChannel=image.channelDefinition?.alpha ?? (maskMode ? image.components-1 : undefined);
    return {...image,maskMode,alphaChannel,
        colorSpace:imageColorSpaceForComponentCount(image.components-Number(alphaChannel!==undefined))};
}
export function resolvePdfImagePixels(context, stream) {
    const jpxImage = decodeJpxImageStream(context, stream);
    const info = resolvePdfImagePixelInfoFromMetadata(context, stream, jpxImage);
    if (!info) {
        return null;
    }
    if (!jpxImage) return {...info,data:context.decodeStream(stream)};
    const colorComponents=pdfColorComponentCount(info.colorSpace);
    const alphaChannel=jpxImage.alphaChannel;
    if (jpxImage.components-Number(alphaChannel!==undefined)!==colorComponents) return null;
    const colorChannels=jpxImage.channelDefinition?.colors;
    return {...info,data:jpxImage.data,jpx:{components:jpxImage.components,alphaChannel,maskMode:jpxImage.maskMode,colorChannels}};
}
function resolvePdfImagePixelInfoFromMetadata(context, stream, decodedJpx) {
    const dimensions = pdfImageDimensions(context, stream);
    const declaredColorSpace = context.resolve(stream.dict.entries.ColorSpace);
    const named = isPdfName(declaredColorSpace) ? resolvePdfPaintingColorSpace(context.colorContext, context.resources, declaredColorSpace.value) : null;
    const colorSpace = named?.kind === 'Pattern' ? null : named ?? resolvePdfImageColorSpace(context.colorContext, declaredColorSpace);
    const jpxImage = (dimensions
        && colorSpace
        && decodedJpx === undefined)
        ? null
        : decodedJpx === undefined
            ? decodeJpxImageStream(context, stream)
            : decodedJpx;
    const resolvedColorSpace = colorSpace ?? jpxImage?.colorSpace;
    const width = dimensions?.width ?? jpxImage?.width;
    const height = dimensions?.height ?? jpxImage?.height;
    // Table 87 makes the JPEG 2000 codestream authoritative for the sample depth.
    const bitsPerComponent = jpxImage?.bitsPerComponent ?? dimensions?.bitsPerComponent;
    return resolvedColorSpace && width && height && bitsPerComponent
        ? {
            width,
            height,
            bitsPerComponent,
            colorSpace: resolvedColorSpace,
        }
        : null;
}
export function resolvePdfImagePixelInfo(context, stream) {
    return resolvePdfImagePixelInfoFromMetadata(context, stream);
}
