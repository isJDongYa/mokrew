import type { PdfDictValue, PdfKeywordValue, PdfNameValue, PdfRefValue, PdfStreamValue } from './valueTypes.js';
export type * from './valueTypes.js';
export type * from '../../canvas/renderTypes.js';
export function objectKey(objectNumber: number | undefined, generationNumber: number | undefined) {
    return `${objectNumber} ${generationNumber}`;
}
export function isPdfName(value: unknown): value is PdfNameValue {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && (value as Partial<PdfNameValue>).kind === 'name'
        && typeof (value as Partial<PdfNameValue>).value === 'string');
}
export function isPdfRef(value: unknown): value is PdfRefValue {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && (value as Partial<PdfRefValue>).kind === 'ref'
        && typeof (value as Partial<PdfRefValue>).objectNumber === 'number'
        && typeof (value as Partial<PdfRefValue>).generationNumber === 'number');
}
export function isPdfKeyword(value: unknown): value is PdfKeywordValue {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && (value as Partial<PdfKeywordValue>).kind === 'keyword'
        && typeof (value as Partial<PdfKeywordValue>).value === 'string');
}
export function isPdfDict(value: unknown): value is PdfDictValue {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && (value as Partial<PdfDictValue>).kind === 'dict'
        && typeof (value as Partial<PdfDictValue>).entries === 'object'
        && (value as Partial<PdfDictValue>).entries !== null);
}
const immutableStreamData = new WeakSet();
export function markPdfStreamDataFrozen(value: PdfStreamValue) {
    immutableStreamData.add(value);
}
export function isPdfStream(value: unknown): value is PdfStreamValue {
    return Boolean(value
        && typeof value === 'object'
        && !Array.isArray(value)
        && (value as Partial<PdfStreamValue>).kind === 'stream'
        && isPdfDict((value as Partial<PdfStreamValue>).dict)
        && (immutableStreamData.has(value) || Buffer.isBuffer((value as Partial<PdfStreamValue>).data)));
}
