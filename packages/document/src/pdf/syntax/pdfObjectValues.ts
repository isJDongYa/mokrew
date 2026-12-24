import type { PdfDictValue, PdfNameValue, PdfRefValue, PdfStreamValue } from './valueTypes.js';

export function maxPdfObjectNumber(model: { trailer: PdfDictValue; xref: { entries: ReadonlyMap<string, { objectNumber: number }> }; objects: ReadonlyMap<string, { objectNumber: number }> }) {
    const size = model.trailer.entries.Size;
    let maximum = typeof size === 'number' && Number.isSafeInteger(size) && size > 0 ? size - 1 : 0;
    for (const entry of model.xref.entries.values()) maximum = Math.max(maximum, entry.objectNumber);
    for (const object of model.objects.values()) maximum = Math.max(maximum, object.objectNumber);
    return maximum;
}

export function pdfRef(objectNumber: number): PdfRefValue { return { kind: 'ref', objectNumber, generationNumber: 0 }; }
export function pdfName(value: string): PdfNameValue { return { kind: 'name', value }; }
export function pdfDict(entries: Record<string, unknown>): PdfDictValue { return { kind: 'dict', entries } as PdfDictValue; }
export function pdfStream(data: Buffer, entries: Record<string, unknown> = {}): PdfStreamValue { return { kind: 'stream', dict: pdfDict(entries), data }; }
