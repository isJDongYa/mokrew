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
import type { PdfCapabilityIssue, PdfImageResourceCapabilitySummary, PdfPageModel } from '../../pdfTypes.js';
import type { PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../pdfDocumentModel.js';
import { createPdfImageEncodingContext } from '../../content/pdfStreamContexts.js';
import { resolvePdfImageMask } from '../../image/pdfImages.js';
import { resolvePdfImagePixelInfo } from '../../image/pdfImagePixelInfo.js';
import { pdfBooleanValue, pdfDictFromValue, pdfDictValue, pdfNameValue, pdfNumberArray, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { addUniqueCapabilityIssue } from './pdfCapabilityIssues.js';
function isImageXObject(stream: PdfStreamValue): boolean {
    return pdfNameValue(stream.dict.entries.Subtype) === 'Image';
}
function imageXObjectStream(document: PdfDocumentModel, value: PdfValue): PdfStreamValue | null {
    const resolved = resolvePdfValue(document.objects, value);
    return isPdfStream(resolved) && isImageXObject(resolved) ? resolved : null;
}
function objectNumberFromValue(value: PdfValue): number | undefined {
    return isPdfRef(value) ? value.objectNumber : undefined;
}
function colorKeyMaskIsSupported(value: PdfValue | undefined): boolean {
    if (typeof value === 'undefined') {
        return true;
    }
    const ranges = pdfNumberArray(value);
    return Boolean(ranges && ranges.length > 0 && ranges.length % 2 === 0);
}
function imageMaskIsSupported(context: ReturnType<typeof createPdfImageEncodingContext>, stream: PdfStreamValue): boolean {
    try {
        return Boolean(resolvePdfImageMask(context, stream));
    }
    catch {
        return false;
    }
}
function softMaskIsSupported(context: ReturnType<typeof createPdfImageEncodingContext>, stream: PdfStreamValue): boolean {
    try {
        const info = resolvePdfImagePixelInfo(context, stream);
        return info?.colorSpace.kind === 'DeviceGray';
    }
    catch {
        return false;
    }
}
function imagePixelsAreSupported(context: ReturnType<typeof createPdfImageEncodingContext>, stream: PdfStreamValue): boolean {
    try {
        return Boolean(resolvePdfImagePixelInfo(context, stream));
    }
    catch {
        return false;
    }
}
function maskEntriesAreSupported(document: PdfDocumentModel, context: ReturnType<typeof createPdfImageEncodingContext>, stream: PdfStreamValue): boolean {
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
function imageResourceIsSupported(document: PdfDocumentModel, context: ReturnType<typeof createPdfImageEncodingContext>, stream: PdfStreamValue): boolean {
    if (pdfBooleanValue(stream.dict.entries.ImageMask) === true) {
        return imageMaskIsSupported(context, stream);
    }
    return imagePixelsAreSupported(context, stream) && maskEntriesAreSupported(document, context, stream);
}
export function analyzePdfPageImageResourceCapabilities(document: PdfDocumentModel, page: PdfPageModel, issues: PdfCapabilityIssue[]): PdfImageResourceCapabilitySummary {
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
            ...optionalField('objectNumber', objectNumberFromValue(value)),
        });
    }
    return { hasImageXObjects };
}
