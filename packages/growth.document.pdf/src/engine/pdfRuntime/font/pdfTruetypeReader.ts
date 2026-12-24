/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import type { PdfSfntTable } from '../pdfTypes.js';
export function readPdfUInt16(data: Buffer, offset: number): number | null {
    return offset + 2 <= data.length ? data.readUInt16BE(offset) : null;
}
export function readPdfInt16(data: Buffer, offset: number): number | null {
    return offset + 2 <= data.length ? data.readInt16BE(offset) : null;
}
export function readPdfUInt32(data: Buffer, offset: number): number | null {
    return offset + 4 <= data.length ? data.readUInt32BE(offset) : null;
}
export function readPdfFixed2Dot14(data: Buffer, offset: number): number | null {
    const value = readPdfInt16(data, offset);
    return typeof value === 'number' ? value / 16384 : null;
}
export function readPdfSfntTables(data: Buffer, sfntOffset = 0): Map<string, PdfSfntTable> | null {
    const numTables = readPdfUInt16(data, sfntOffset + 4);
    if (typeof numTables !== 'number' || sfntOffset + 12 + (numTables * 16) > data.length) {
        return null;
    }
    const tables = new Map<string, PdfSfntTable>();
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
export function pdfSfntTableSlice(data: Buffer, tables: Map<string, PdfSfntTable>, tag: string): Buffer | null {
    const table = tables.get(tag);
    return table ? data.subarray(table.offset, table.offset + table.length) : null;
}
export function parsePdfLoca(loca: Buffer, glyphCount: number, indexToLocFormat: number): number[] | null {
    const offsets: number[] = [];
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
