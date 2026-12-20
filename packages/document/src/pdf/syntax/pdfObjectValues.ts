// @ts-nocheck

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
