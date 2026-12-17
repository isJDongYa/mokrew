// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/syntax/pdfValueAccessors.mjs
import { isPdfDict, isPdfName, isPdfRef, isPdfStream, objectKey, } from './pdfValues.js';
export function resolvePdfValue(objects, value, depth = 0) {
    if (typeof value === 'undefined') {
        return undefined;
    }
    if (depth > 40) {
        return value;
    }
    if (isPdfRef(value)) {
        const object = objects.get(objectKey(value.objectNumber, value.generationNumber));
        return object ? resolvePdfValue(objects, object.value, depth + 1) : null;
    }
    return value;
}
export function pdfDictValue(objects, dict, key) {
    // A null dictionary value is semantically absent. Keep the parsed
    // entries and array positions intact for source inspection and writing.
    if (!dict || !Object.hasOwn(dict.entries, key)) return undefined;
    return resolvePdfValue(objects, dict.entries[key]) ?? undefined;
}
export function pdfBooleanValue(value) {
    return typeof value === 'boolean' ? value : null;
}
export function pdfNumericValue(value) {
    return typeof value === 'number' && Number.isFinite(value) ? value : null;
}
export function pdfIntegerValue(value) {
    return typeof value === 'number' && Number.isInteger(value) ? value : null;
}
export function pdfNameValue(value) {
    return isPdfName(value) ? value.value : null;
}
export function pdfArrayValue(value) {
    return Array.isArray(value) ? value : [];
}
export function pdfDictFromValue(value) {
    return isPdfDict(value) ? value : null;
}
export function pdfStreamFromValue(value) {
    return isPdfStream(value) ? value : null;
}
export function pdfNumberArray(value) {
    if (!Array.isArray(value)) {
        return null;
    }
    const values = value.filter((entry) => typeof entry === 'number' && Number.isFinite(entry));
    return values.length === value.length ? values : null;
}
export function pdfNameArray(value) {
    if (!Array.isArray(value)) {
        return null;
    }
    const values = value.filter(isPdfName).map((entry) => entry.value);
    return values.length === value.length ? values : null;
}
