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
import type { PdfCapabilityFeature, PdfCapabilityIssue } from '../../pdfTypes.js';
import type { PdfDocumentModel } from '../pdfDocumentModel.js';
import { getUnsupportedPdfStreamFilters } from '../../filters/pdfFilters.js';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { addUniqueCapabilityIssue } from './pdfCapabilityIssues.js';
export function analyzePdfStreamFilterCapabilities(document: PdfDocumentModel, issues: PdfCapabilityIssue[]): PdfCapabilityFeature {
    const unsupportedFilters = new Set<string>();
    for (const object of document.objects.values()) {
        if (!isPdfStream(object.value)) {
            continue;
        }
        for (const filter of getUnsupportedPdfStreamFilters(object.value.dict)) {
            if (!unsupportedFilters.has(filter)) {
                unsupportedFilters.add(filter);
                addUniqueCapabilityIssue(issues, {
                    feature: `stream-filter:${filter}`,
                    status: 'unsupported',
                    detail: `${filter} stream decoding is not implemented for this PDF parameter set in the native PDF core.`,
                    objectNumber: object.objectNumber,
                });
            }
        }
    }
    return unsupportedFilters.size > 0
        ? {
            status: 'unsupported',
            detail: `Unsupported standard filters: ${Array.from(unsupportedFilters).sort().join(', ')}.`,
        }
        : {
            status: 'supported',
            detail: 'ASCIIHex, ASCII85, LZW, Flate, RunLength, DCT JPEG, JPX JPEG 2000, JBIG2, CCITT Group 3 1-D/mixed 2-D, CCITT Group 4, Crypt Identity, and predictor decoding are available.',
        };
}
