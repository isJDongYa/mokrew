// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfTruetypeReader.mjs
export function readPdfUInt16(data, offset) {
    return offset + 2 <= data.length ? data.readUInt16BE(offset) : null;
}
export function readPdfInt16(data, offset) {
    return offset + 2 <= data.length ? data.readInt16BE(offset) : null;
}
export function readPdfUInt32(data, offset) {
    return offset + 4 <= data.length ? data.readUInt32BE(offset) : null;
}
export function readPdfFixed2Dot14(data, offset) {
    const value = readPdfInt16(data, offset);
    return typeof value === 'number' ? value / 16384 : null;
}
export function readPdfSfntTables(data, sfntOffset = 0) {
    const numTables = readPdfUInt16(data, sfntOffset + 4);
    if (typeof numTables !== 'number' || sfntOffset + 12 + (numTables * 16) > data.length) {
        return null;
    }
    const tables = new Map();
    for (let index = 0; index < numTables; index += 1) {
        const recordOffset = sfntOffset + 12 + (index * 16);
        const tag = data.toString('ascii', recordOffset, recordOffset + 4);
        const offset = readPdfUInt32(data, recordOffset + 8);
        const length = readPdfUInt32(data, recordOffset + 12);
        if (typeof offset !== 'number' || typeof length !== 'number' || offset < 0 || length < 0 || offset + length > data.length) {
            return null;
        }
        tables.set(tag, { offset, length });
    }
    return tables;
}
export function pdfSfntTableSlice(data, tables, tag) {
    const table = tables.get(tag);
    return table ? data.subarray(table.offset, table.offset + table.length) : null;
}
export function parsePdfLoca(loca, glyphCount, indexToLocFormat) {
    const offsets = [];
    for (let index = 0; index <= glyphCount; index += 1) {
        if (indexToLocFormat === 0) {
            const value = readPdfUInt16(loca, index * 2);
            if (typeof value !== 'number')
                return null;
            offsets.push(value * 2);
        }
        else {
            const value = readPdfUInt32(loca, index * 4);
            if (typeof value !== 'number')
                return null;
            offsets.push(value);
        }
    }
    return offsets;
}
