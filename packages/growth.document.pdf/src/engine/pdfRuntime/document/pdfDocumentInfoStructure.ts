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
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import {
    pdfStructureRefKey,
    pdfStructureResolvedDict,
    pdfStructureStringValue,
} from './pdfDocumentStructureHelpers.js';

function documentInfoValue(value: PdfValue) {
    if (typeof value === 'string') return pdfStructureStringValue(value);
    if (typeof value === 'number' || typeof value === 'boolean') return value;
    return pdfNameValue(value);
}

export function extractPdfDocumentInfo(document: PdfDocumentModel) {
    const infoValue = document.trailer.entries.Info;
    const info = pdfStructureResolvedDict(document, infoValue);
    if (!info) return undefined;
    const snapshot: Record<string, PdfValue | undefined> = {
        ...(isPdfRef(infoValue) ? { ref: pdfStructureRefKey(infoValue) } : {}),
    };
    for (const [key, value] of Object.entries(info.entries)) {
        if (key==='AAPL:Keywords') {
            const keywords=document.resolve(value);
            if (Array.isArray(keywords)) {
                snapshot[key]=keywords.map(item=>pdfStructureStringValue(document.resolve(item)))
                    .filter(item=>typeof item==='string');
                continue;
            }
        }
        const decoded = documentInfoValue(value);
        if (decoded !== undefined) snapshot[key] = decoded;
    }
    return Object.freeze(snapshot);
}
