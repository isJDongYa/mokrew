// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfOutlineStructure.mjs
import { pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfStructureRefKey, pdfStructureResolvedDict, pdfStructureStringValue, } from './pdfDocumentStructureHelpers.js';
import { extractPdfDestinationSnapshot } from './pdfDestinationStructure.js';
function extractOutlineUrl(document, item) {
    const action = pdfStructureResolvedDict(document, item.entries.A);
    if (!action || pdfNameValue(action.entries.S) !== 'URI') {
        return undefined;
    }
    return pdfStructureStringValue(action.entries.URI);
}
function extractOutlineDestination(document, item, namedDestinations) {
    const action = pdfStructureResolvedDict(document, item.entries.A);
    const destination = item.entries.Dest
        ?? (action && pdfNameValue(action.entries.S) === 'GoTo' ? action.entries.D : undefined);
    const authored = action && pdfNameValue(action.entries.S) === 'GoTo' ? action.entries.SD : undefined;
    return extractPdfDestinationSnapshot(document, destination, namedDestinations, authored) ?? {};
}
function extractOutlineItems(document, first, namedDestinations, visited = new Set(), depth = 0) {
    if (depth > 40) {
        return [];
    }
    const items = [];
    let current = first;
    while (typeof current !== 'undefined' && current !== null) {
        const currentKey = pdfStructureRefKey(current);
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
        const outlineItem = {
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
export function extractPdfOutline(document, namedDestinations) {
    const outlines = pdfStructureResolvedDict(document, document.catalog.entries.Outlines);
    return outlines ? extractOutlineItems(document, outlines.entries.First, namedDestinations) : [];
}
