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
import { sanitizePdfResourceToken } from '../document/pdfResourceIds.js';
import { createPdfFixed16, createPdfInt16, createPdfUint16, createPdfUint32, padPdfTable4, pdfTableChecksum, } from './pdfFontBinary.js';
export function buildPdfNameTable(displayName: string): Buffer {
    const names: [number, string][] = [
        [1, displayName],
        [2, 'Regular'],
        [4, displayName],
        [6, sanitizePdfResourceToken(displayName)],
    ];
    const strings: Buffer[] = [];
    const records: Buffer[] = [];
    let offset = 0;
    for (const [nameId, value] of names) {
        const encoded = Buffer.from(value, 'utf16le').swap16();
        records.push(Buffer.concat([
            createPdfUint16(3),
            createPdfUint16(1),
            createPdfUint16(0x0409),
            createPdfUint16(nameId),
            createPdfUint16(encoded.length),
            createPdfUint16(offset),
        ]));
        strings.push(encoded);
        offset += encoded.length;
    }
    return Buffer.concat([
        createPdfUint16(0),
        createPdfUint16(records.length),
        createPdfUint16(6 + records.length * 12),
        ...records,
        ...strings,
    ]);
}
export function buildPdfOs2Table(firstChar: number, lastChar: number, glyphWidths: number[], bbox: number[], weight: number): Buffer {
    const avgWidth = glyphWidths.length > 0
        ? Math.round(glyphWidths.reduce((sum, width) => sum + width, 0) / glyphWidths.length)
        : 500;
    const ascent = Math.max(1, Math.round(bbox[3] ?? 900));
    const descent = Math.min(-1, Math.round(bbox[1] ?? -200));
    return Buffer.concat([
        createPdfUint16(3),
        createPdfInt16(avgWidth),
        createPdfUint16(Math.max(1, Math.min(1000, Math.round(weight || 400)))),
        createPdfUint16(5),
        createPdfUint16(0),
        createPdfInt16(650), createPdfInt16(699), createPdfInt16(0), createPdfInt16(140),
        createPdfInt16(650), createPdfInt16(699), createPdfInt16(0), createPdfInt16(140),
        createPdfInt16(50), createPdfInt16(250), createPdfInt16(0), createPdfInt16(0), createPdfInt16(0),
        Buffer.alloc(10),
        createPdfUint32(0), createPdfUint32(0), createPdfUint32(0), createPdfUint32(0),
        Buffer.from('ECHC', 'ascii'),
        createPdfUint16(0x0040),
        createPdfUint16(firstChar),
        createPdfUint16(lastChar),
        createPdfInt16(ascent),
        createPdfInt16(descent),
        createPdfInt16(0),
        createPdfUint16(Math.max(1, ascent)),
        createPdfUint16(Math.max(1, Math.abs(descent))),
        createPdfUint32(0),
        createPdfUint32(0),
        createPdfInt16(ascent),
        createPdfInt16(descent),
        createPdfUint16(0),
    ]);
}
export function buildPdfPostTable(): Buffer {
    return Buffer.concat([
        createPdfUint32(0x00030000),
        createPdfUint32(0),
        createPdfInt16(-75),
        createPdfInt16(50),
        createPdfUint32(0),
        createPdfUint32(0),
        createPdfUint32(0),
        createPdfUint32(0),
        createPdfUint32(0),
    ]);
}
export function buildPdfSfnt(tables: Record<string, Buffer>): Buffer {
    const tags = Object.keys(tables).sort();
    const numTables = tags.length;
    const searchPower = 2 ** Math.floor(Math.log2(numTables));
    const header = Buffer.concat([
        Buffer.from('OTTO', 'ascii'),
        createPdfUint16(numTables),
        createPdfUint16(searchPower * 16),
        createPdfUint16(Math.floor(Math.log2(searchPower))),
        createPdfUint16(numTables * 16 - searchPower * 16),
    ]);
    let offset = 12 + numTables * 16;
    const records: Buffer[] = [];
    const tableBuffers: Buffer[] = [];
    let headTableOffset = -1;
    for (const tag of tags) {
        const table = tables[tag] ?? Buffer.alloc(0);
        const padded = padPdfTable4(table);
        if (tag === 'head') {
            headTableOffset = offset;
        }
        records.push(Buffer.concat([
            Buffer.from(tag, 'ascii'),
            createPdfUint32(pdfTableChecksum(table)),
            createPdfUint32(offset),
            createPdfUint32(table.length),
        ]));
        tableBuffers.push(padded);
        offset += padded.length;
    }
    const font = Buffer.concat([header, ...records, ...tableBuffers]);
    if (headTableOffset >= 0) {
        font.writeUInt32BE(0, headTableOffset + 8);
        const adjustment = (0xb1b0afba - pdfTableChecksum(font)) >>> 0;
        font.writeUInt32BE(adjustment, headTableOffset + 8);
    }
    return font;
}
export { createPdfFixed16 };
