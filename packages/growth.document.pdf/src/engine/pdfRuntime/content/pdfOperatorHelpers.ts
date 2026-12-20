// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfOperatorHelpers.mjs
import { isPdfDict, isPdfKeyword, isPdfName, isPdfRef, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
export function pdfLineCapStyle(value) {
    if (value === 0)
        return 'butt';
    if (value === 1)
        return 'round';
    if (value === 2)
        return 'square';
    return null;
}
export function pdfLineJoinStyle(value) {
    if (value === 0)
        return 'miter';
    if (value === 1)
        return 'round';
    if (value === 2)
        return 'bevel';
    return null;
}
export function serializePdfOperand(value) {
    if (isPdfName(value))
        return `/${value.value}`;
    if (isPdfRef(value))
        return `${value.objectNumber} ${value.generationNumber} R`;
    if (isPdfKeyword(value))
        return value.value;
    if (Array.isArray(value))
        return value.map(serializePdfOperand);
    if (isPdfDict(value))
        return Object.keys(value.entries);
    if (isPdfStream(value))
        return { stream: true, length: value.data.byteLength };
    return value;
}
export function lastPdfStringOperand(values) {
    for (let index = values.length - 1; index >= 0; index -= 1) {
        const value = values[index];
        if (typeof value === 'string') {
            return value;
        }
    }
    return '';
}
export function lastPdfNumberOperand(values) {
    for (let index = values.length - 1; index >= 0; index -= 1) {
        const value = values[index];
        if (typeof value === 'number' && Number.isFinite(value)) {
            return value;
        }
    }
    return null;
}
export function lastPdfNumberOperands(values, count) {
    const numbers = values
        .filter((value) => typeof value === 'number' && Number.isFinite(value))
        .slice(-count);
    return numbers.length === count ? numbers : null;
}
export function clampPdfUnitInterval(value) {
    return Math.min(1, Math.max(0, value));
}
