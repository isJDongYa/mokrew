// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/capabilities/pdfImageResourceCapabilities.mjs
import { createPdfImageEncodingContext } from '../../content/pdfStreamContexts.js';
import { resolvePdfImageMask } from '../../image/pdfImages.js';
import { resolvePdfImagePixelInfo } from '../../image/pdfImagePixelInfo.js';
import { pdfBooleanValue, pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumberArray, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { addUniqueCapabilityIssue } from './pdfCapabilityIssues.js';
function isImageXObject(stream) {
    return pdfNameValue(stream.dict.entries.Subtype) === 'Image';
}
function imageXObjectStream(document, value) {
    const resolved = resolvePdfValue(document.objects, value);
    return isPdfStream(resolved) && isImageXObject(resolved) ? resolved : null;
}
function objectNumberFromValue(value) {
    return isPdfRef(value) ? value.objectNumber : undefined;
}
function colorKeyMaskIsSupported(value) {
    if (typeof value === 'undefined') {
        return true;
    }
    const ranges = pdfNumberArray(value);
    return Boolean(ranges && ranges.length > 0 && ranges.length % 2 === 0);
}
function imageMaskIsSupported(context, stream) {
    try {
        return Boolean(resolvePdfImageMask(context, stream));
    }
    catch {
        return false;
    }
}
function softMaskIsSupported(context, stream) {
    try {
        const info = resolvePdfImagePixelInfo(context, stream);
        return info?.colorSpace.kind === 'DeviceGray';
    }
    catch {
        return false;
    }
}
function imagePixelsAreSupported(context, stream) {
    try {
        return Boolean(resolvePdfImagePixelInfo(context, stream));
    }
    catch {
        return false;
    }
}
function maskEntriesAreSupported(document, context, stream) {
    const maskValue = stream.dict.entries.Mask;
    const resolvedMask = typeof maskValue === 'undefined'
        ? undefined
        : resolvePdfValue(document.objects, maskValue);
    const explicitMaskSupported = isPdfStream(resolvedMask)
        ? imageMaskIsSupported(context, resolvedMask)
        : colorKeyMaskIsSupported(resolvedMask);
    const softMaskValue = pdfDictValue(document.objects, stream.dict, 'SMask');
    const softMaskSupported = typeof softMaskValue === 'undefined'
        || (isPdfStream(softMaskValue) && softMaskIsSupported(context, softMaskValue));
    return explicitMaskSupported && softMaskSupported;
}
function imageResourceIsSupported(document, context, stream) {
    if (pdfBooleanValue(stream.dict.entries.ImageMask) === true) {
        return imageMaskIsSupported(context, stream);
    }
    return imagePixelsAreSupported(context, stream) && maskEntriesAreSupported(document, context, stream);
}
export function analyzePdfPageImageResourceCapabilities(document, page, issues) {
    const xObjects = pdfDictFromValue(pdfDictValue(document.objects, page.resources, 'XObject'));
    if (!xObjects) {
        return { hasImageXObjects: false };
    }
    const context = createPdfImageEncodingContext(document.objects);
    let hasImageXObjects = false;
    for (const [name, value] of Object.entries(xObjects.entries)) {
        const stream = imageXObjectStream(document, value);
        if (!stream) {
            continue;
        }
        hasImageXObjects = true;
        if (imageResourceIsSupported(document, context, stream)) {
            continue;
        }
        addUniqueCapabilityIssue(issues, {
            feature: 'image-xobject',
            status: 'unsupported',
            detail: `Image XObject ${name} uses pixel, mask, or color data outside the native PDF 2.0 image renderer.`,
            pageNumber: page.pageNumber,
            objectNumber: objectNumberFromValue(value),
        });
    }
    return { hasImageXObjects };
}
