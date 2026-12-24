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
import { readPdfInt16, readPdfUInt16, readPdfUInt32, } from './pdfTruetypeReader.js';
function parseCmapFormat0(subtable: Buffer) {
    const mapping = new Map<number, number>();
    if (subtable.length < 262) return mapping;
    for (let code = 0; code < 256; code += 1) {
        const glyph = subtable[6 + code];
        if (glyph) mapping.set(code, glyph);
    }
    return mapping;
}
function parseCmapFormat6(subtable: Buffer) {
    const mapping = new Map<number, number>();
    const first = readPdfUInt16(subtable, 6);
    const count = readPdfUInt16(subtable, 8);
    if (first === null || count === null || first + count > 0x10000 || 10 + 2 * count > subtable.length) return mapping;
    for (let index = 0; index < count; index += 1) {
        const glyph = readPdfUInt16(subtable, 10 + index * 2);
        if (glyph) mapping.set(first + index, glyph);
    }
    return mapping;
}
function parseCmapFormat4(subtable: Buffer): Map<number, number> {
    const mapping = new Map<number, number>();
    const segCountX2 = readPdfUInt16(subtable, 6);
    if (typeof segCountX2 !== 'number' || segCountX2 % 2 !== 0) {
        return mapping;
    }
    const segCount = segCountX2 / 2;
    const endCodeOffset = 14;
    const startCodeOffset = endCodeOffset + (segCount * 2) + 2;
    const idDeltaOffset = startCodeOffset + (segCount * 2);
    const idRangeOffsetOffset = idDeltaOffset + (segCount * 2);
    if (idRangeOffsetOffset + (segCount * 2) > subtable.length) {
        return mapping;
    }
    for (let segment = 0; segment < segCount; segment += 1) {
        const endCode = readPdfUInt16(subtable, endCodeOffset + (segment * 2));
        const startCode = readPdfUInt16(subtable, startCodeOffset + (segment * 2));
        const idDelta = readPdfInt16(subtable, idDeltaOffset + (segment * 2));
        const idRangeOffset = readPdfUInt16(subtable, idRangeOffsetOffset + (segment * 2));
        if (typeof startCode !== 'number'
            || typeof endCode !== 'number'
            || typeof idDelta !== 'number'
            || typeof idRangeOffset !== 'number'
            || startCode === 0xffff) {
            continue;
        }
        for (let codePoint = startCode; codePoint <= endCode; codePoint += 1) {
            let glyphIndex = 0;
            if (idRangeOffset === 0) {
                glyphIndex = (codePoint + idDelta) & 0xffff;
            }
            else {
                const glyphOffset = idRangeOffsetOffset + (segment * 2) + idRangeOffset + ((codePoint - startCode) * 2);
                const rawGlyphIndex = readPdfUInt16(subtable, glyphOffset);
                if (typeof rawGlyphIndex !== 'number') {
                    continue;
                }
                glyphIndex = rawGlyphIndex === 0 ? 0 : (rawGlyphIndex + idDelta) & 0xffff;
            }
            if (glyphIndex !== 0) {
                mapping.set(codePoint, glyphIndex);
            }
        }
    }
    return mapping;
}
function parseCmapFormat12(subtable: Buffer): Map<number, number> {
    const mapping = new Map<number, number>();
    const groups = readPdfUInt32(subtable, 12);
    if (typeof groups !== 'number') {
        return mapping;
    }
    for (let index = 0; index < groups; index += 1) {
        const offset = 16 + (index * 12);
        const startCode = readPdfUInt32(subtable, offset);
        const endCode = readPdfUInt32(subtable, offset + 4);
        const startGlyph = readPdfUInt32(subtable, offset + 8);
        if (typeof startCode !== 'number' || typeof endCode !== 'number' || typeof startGlyph !== 'number') {
            continue;
        }
        for (let codePoint = startCode; codePoint <= endCode && codePoint - startCode < 65536; codePoint += 1) {
            mapping.set(codePoint, startGlyph + codePoint - startCode);
        }
    }
    return mapping;
}
export function parsePdfTrueTypeCmap(data: Buffer): { unicode: Map<number, number>; encoded: Map<number, number> } {
    const empty = new Map<number, number>();
    const tableCount = readPdfUInt16(data, 2);
    if (typeof tableCount !== 'number') {
        return { unicode: empty, encoded: empty };
    }
    const subtables: Array<{ platform: number; encoding: number; offset: number; length: number; format: number }> = [];
    for (let index = 0; index < tableCount; index += 1) {
        const recordOffset = 4 + (index * 8);
        const platform = readPdfUInt16(data, recordOffset);
        const encoding = readPdfUInt16(data, recordOffset + 2);
        const offset = readPdfUInt32(data, recordOffset + 4);
        if (typeof platform !== 'number' || typeof encoding !== 'number' || typeof offset !== 'number' || offset + 2 > data.length) {
            continue;
        }
        const format = readPdfUInt16(data, offset);
        if (format===null || ![0, 4, 6, 12].includes(format)) continue;
        const length = format === 12 ? readPdfUInt32(data, offset + 4) : readPdfUInt16(data, offset + 2);
        if (typeof length === 'number' && length > 0 && offset + length <= data.length) subtables.push({ platform, encoding, offset, length, format:format });
    }
    subtables.sort((left, right) => {
        const score = (entry: typeof left) => {
            if (entry.platform === 3 && entry.encoding === 10 && entry.format === 12)
                return 0;
            if (entry.platform === 3 && entry.encoding === 1 && entry.format === 4)
                return 1;
            if (entry.platform === 0 && entry.format === 4)
                return 2;
            return 3;
        };
        return score(left) - score(right);
    });
    const parse = (entry: (typeof subtables)[number] | undefined) => {
        if (!entry) return empty;
        const subtable = data.subarray(entry.offset, entry.offset + entry.length);
        if (entry.format === 12) return parseCmapFormat12(subtable);
        if (entry.format === 6) return parseCmapFormat6(subtable);
        return entry.format === 0 ? parseCmapFormat0(subtable) : parseCmapFormat4(subtable);
    };
    const isWindowsSymbol = (entry: (typeof subtables)[number]) => entry.platform === 3 && entry.encoding === 0;
    const isMacRoman = (entry: (typeof subtables)[number]) => entry.platform === 1 && entry.encoding === 0;
    const unicode = subtables.find(entry => entry.platform === 0 || entry.platform === 3 && (entry.encoding === 1 || entry.encoding === 10));
    const compatible = subtables.find(entry => entry.format === 4 || entry.format === 12);
    const encoded = subtables.find(isWindowsSymbol) ?? subtables.find(isMacRoman);
    return { unicode: parse(unicode ?? compatible), encoded: parse(encoded) };
}
