// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfDocumentInfoStructure.mjs
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import {
    pdfStructureRefKey,
    pdfStructureResolvedDict,
    pdfStructureStringValue,
} from './pdfDocumentStructureHelpers.js';

function documentInfoValue(value) {
    if (typeof value === 'string') return pdfStructureStringValue(value);
    if (typeof value === 'number' || typeof value === 'boolean') return value;
    return pdfNameValue(value);
}

export function extractPdfDocumentInfo(document) {
    const infoValue = document.trailer.entries.Info;
    const info = pdfStructureResolvedDict(document, infoValue);
    if (!info) return undefined;
    const snapshot = {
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
