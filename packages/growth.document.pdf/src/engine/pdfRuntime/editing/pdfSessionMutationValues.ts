// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfSessionMutationValues.mjs
import { isPdfDict, isPdfRef } from '../syntax/pdfValues.js';

export function resolvePdfArray(model, value) {
    if (value === undefined) return [];
    const resolved = model.resolve(value);
    return Array.isArray(resolved) ? [...resolved] : [];
}

export function appendPdfPageContent(model, contents, streamRef) {
    if (contents === undefined || contents === null) return streamRef;
    const resolved = model.resolve(contents);
    return Array.isArray(resolved) ? [...resolved, streamRef] : [contents, streamRef];
}

export function maxPdfObjectNumber(model) {
    const size = model.trailer.entries.Size;
    let maximum = Number.isSafeInteger(size) && size > 0 ? size - 1 : 0;
    for (const entry of model.xref.entries.values()) maximum = Math.max(maximum, entry.objectNumber);
    for (const object of model.objects.values()) maximum = Math.max(maximum, object.objectNumber);
    return maximum;
}

export function pdfRef(objectNumber) { return { kind: 'ref', objectNumber, generationNumber: 0 }; }
export function pdfName(value) { return { kind: 'name', value }; }
export function pdfDict(entries) { return { kind: 'dict', entries }; }
export function pdfStream(data, entries = {}) { return { kind: 'stream', dict: pdfDict(entries), data }; }

export function resolvedPdfDict(model, value) {
    const resolved = model.resolve(value);
    return isPdfDict(resolved) ? resolved : null;
}

export function samePdfRef(left, right) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}
