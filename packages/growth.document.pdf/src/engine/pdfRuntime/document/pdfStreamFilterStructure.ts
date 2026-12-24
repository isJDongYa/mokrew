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
import type { PdfStreamFilterSnapshot, PdfStreamFilterStepSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { canonicalPdfStreamFilterName, getPdfStreamDecodeParams, getPdfStreamFilters, } from '../filters/pdfFilters.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey } from './pdfDocumentStructureHelpers.js';
function cryptStepSnapshot(document: PdfDocumentModel, index: number, name: string, cryptFilterName: string | null): PdfStreamFilterStepSnapshot {
    const snapshot: PdfStreamFilterStepSnapshot = {
        index,
        name,
        canonicalName: 'Crypt',
    };
    if (!cryptFilterName) {
        return snapshot;
    }
    snapshot.cryptFilterName = cryptFilterName;
    if (cryptFilterName === 'Identity') {
        snapshot.cryptMethod = 'Identity';
        return snapshot;
    }
    const cryptFilter = document.security.cryptFilters.find((entry) => entry.name === cryptFilterName);
    if (cryptFilter?.method) {
        snapshot.cryptMethod = cryptFilter.method;
    }
    if (cryptFilter?.authEvent) {
        snapshot.authEvent = cryptFilter.authEvent;
    }
    return snapshot;
}
function streamFilterSteps(document: PdfDocumentModel, value: unknown): PdfStreamFilterStepSnapshot[] {
    if (!isPdfStream(value)) {
        return [];
    }
    const filters = getPdfStreamFilters(value.dict);
    const params = getPdfStreamDecodeParams(value.dict);
    return filters.map((name, index) => {
        const canonicalName = canonicalPdfStreamFilterName(name);
        if (canonicalName === 'Crypt') {
            return cryptStepSnapshot(document, index, name, pdfNameValue(params[index]?.entries.Name));
        }
        return {
            index,
            name,
            canonicalName,
        };
    });
}
export function extractPdfStreamFilters(document: PdfDocumentModel): PdfStreamFilterSnapshot[] {
    return Array.from(document.objects.values())
        .filter((object) => isPdfStream(object.value))
        .map((object) => ({
        ref: pdfStructureRefKey(object) ?? `${object.objectNumber}:${object.generationNumber}`,
        filters: streamFilterSteps(document, object.value),
    }))
        .sort((a, b) => {
        const [aObject = 0, aGeneration = 0] = a.ref.split(':').map(Number);
        const [bObject = 0, bGeneration = 0] = b.ref.split(':').map(Number);
        return aObject - bObject || aGeneration - bGeneration;
    });
}
