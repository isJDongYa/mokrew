// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfSessionMutationValues.mjs
import { normalPdfAnnotationAppearanceValue } from '../document/pdfAnnotationAppearanceResolver.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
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

// An annotation may share its appearance and state dictionaries with other
// objects. Replace only the edited normal appearance, never the shared input.
export function setPdfNormalAppearance(model, entries, reference) {
    const appearance = resolvedPdfDict(model, entries.AP)?.entries ?? {};
    const states = resolvedPdfDict(model, appearance.N)?.entries;
    let normal = reference;
    if (states) {
        let state = pdfNameValue(model.resolve(entries.AS));
        if (!state) {
            const selected = normalPdfAnnotationAppearanceValue(model.objects, pdfDict(entries));
            state = selected && Object.keys(states).find(key => states[key] === selected);
            if (!state) {
                state = 'Default';
                for (let n = 1; Object.hasOwn(states, state); n++) state = 'Default' + n;
            }
            entries.AS = pdfName(state);
        }
        normal = pdfDict({ ...states, [state]: reference });
    } else if (!resolvedPdfDict(model, appearance.R) && !resolvedPdfDict(model, appearance.D)) {
        delete entries.AS;
    }
    entries.AP = pdfDict({ ...appearance, N: normal });
}
