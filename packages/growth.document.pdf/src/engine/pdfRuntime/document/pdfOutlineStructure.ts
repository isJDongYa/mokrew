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
import type { PdfOutlineItemSnapshot } from '../pdfTypes.js';
import type { PdfDictValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey, pdfStructureResolvedDict, pdfStructureStringValue, } from './pdfDocumentStructureHelpers.js';
import { extractPdfDestinationSnapshot } from './pdfDestinationStructure.js';
function extractOutlineUrl(document: PdfDocumentModel, item: PdfDictValue): string | undefined {
    const action = pdfStructureResolvedDict(document, item.entries.A);
    if (!action || pdfNameValue(action.entries.S) !== 'URI') {
        return undefined;
    }
    return pdfStructureStringValue(action.entries.URI);
}
function extractOutlineDestination(document: PdfDocumentModel, item: PdfDictValue, namedDestinations: import('./pdfDestinationStructure.js').PdfNamedDestinations) {
    const action = pdfStructureResolvedDict(document, item.entries.A);
    const destination = item.entries.Dest
        ?? (action && pdfNameValue(action.entries.S) === 'GoTo' ? action.entries.D : undefined);
    const authored = action && pdfNameValue(action.entries.S) === 'GoTo' ? action.entries.SD : undefined;
    return extractPdfDestinationSnapshot(document, destination, namedDestinations, authored) ?? {};
}
function extractOutlineItems(document: PdfDocumentModel, first: PdfValue | undefined, namedDestinations: import('./pdfDestinationStructure.js').PdfNamedDestinations, visited = new Set<string>(), depth = 0): PdfOutlineItemSnapshot[] {
    if (depth > 40) {
        return [];
    }
    const items: PdfOutlineItemSnapshot[] = [];
    let current: PdfValue | undefined = first;
    while (typeof current !== 'undefined' && current !== null) {
        const currentKey = pdfStructureRefKey(isPdfRef(current) ? current : null);
        if (currentKey && visited.has(currentKey)) {
            break;
        }
        if (currentKey) {
            visited.add(currentKey);
        }
        const item = pdfStructureResolvedDict(document, current);
        if (!item) {
            break;
        }
        const title = pdfStructureStringValue(item.entries.Title) ?? '';
        const count = pdfNumericValue(item.entries.Count);
        const outlineItem: PdfOutlineItemSnapshot = {
            ...(currentKey ? { id: `outline:${currentKey}`, ref: currentKey } : {}),
            title,
            ...(isPdfRef(item.entries.SE) ? { relatedStructureRef:pdfStructureRefKey(item.entries.SE) } : {}),
            ...extractOutlineDestination(document, item, namedDestinations),
            items: extractOutlineItems(document, item.entries.First, namedDestinations, visited, depth + 1),
        };
        if (typeof count === 'number') {
            outlineItem.count = count;
        }
        const url = extractOutlineUrl(document, item);
        if (url) {
            outlineItem.url = url;
        }
        items.push(outlineItem);
        current = item.entries.Next;
    }
    return items;
}
export function extractPdfOutline(document: PdfDocumentModel, namedDestinations: import('./pdfDestinationStructure.js').PdfNamedDestinations): PdfOutlineItemSnapshot[] {
    const outlines = pdfStructureResolvedDict(document, document.catalog.entries.Outlines);
    return outlines ? extractOutlineItems(document, outlines.entries.First, namedDestinations) : [];
}
