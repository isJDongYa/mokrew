// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/syntax/pdfValues.mjs
export function objectKey(objectNumber, generationNumber) {
    return `${objectNumber} ${generationNumber}`;
}
export function isPdfName(value) {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && value.kind === 'name'
        && typeof value.value === 'string');
}
export function isPdfRef(value) {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && value.kind === 'ref'
        && typeof value.objectNumber === 'number'
        && typeof value.generationNumber === 'number');
}
export function isPdfKeyword(value) {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && value.kind === 'keyword'
        && typeof value.value === 'string');
}
export function isPdfDict(value) {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && value.kind === 'dict'
        && typeof value.entries === 'object'
        && value.entries !== null);
}
export function isPdfStream(value) {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && value.kind === 'stream'
        && isPdfDict(value.dict)
        && Buffer.isBuffer(value.data));
}
