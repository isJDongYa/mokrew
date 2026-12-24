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
import type { PdfCffInfo, PdfFontDefinition } from '../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNumberArray as numberArray, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { pdfCffGlyphNameAliases } from './pdfCffData.js';
import { parsePdfCffInfo } from './pdfCffInfo.js';
import { createPdfFixed16, createPdfInt16, createPdfUint16, createPdfUint32, } from './pdfFontBinary.js';
import { pdfGlyphWidth, } from './pdfFontDefinition.js';
import { glyphNameToUnicode, pdfTextHexKeyFromBytes, } from './pdfTextEncoding.js';
import { buildPdfNameTable, buildPdfOs2Table, buildPdfPostTable, buildPdfSfnt, } from './pdfOpentypeTables.js';
function buildCffUnicodeMap(font: PdfFontDefinition, cffInfo: PdfCffInfo): Map<number, number> {
    const glyphByName = new Map<string, number>();
    cffInfo.glyphNames.forEach((name, index) => {
        for (const alias of pdfCffGlyphNameAliases(name)) {
            if (!glyphByName.has(alias)) {
                glyphByName.set(alias, index);
            }
        }
    });
    const cmap = new Map<number, number>();
    cffInfo.glyphNames.forEach((glyphName, glyphId) => {
        const unicode = glyphNameToUnicode(glyphName);
        const codePoint = unicode ? Array.from(unicode)[0]?.codePointAt(0) : undefined;
        if (typeof codePoint === 'number') {
            cmap.set(codePoint, glyphId);
        }
    });
    for (let code = 0; code <= 255; code += 1) {
        const glyphName = font.encodingGlyphNames.get(code);
        if (!glyphName) {
            continue;
        }
        const glyphId = pdfCffGlyphNameAliases(glyphName)
            .map((alias) => glyphByName.get(alias))
            .find((entry) => typeof entry === 'number');
        if (typeof glyphId !== 'number') {
            continue;
        }
        let unicode = font.toUnicode?.entries.get(pdfTextHexKeyFromBytes([code])) ?? font.encoding.get(code) ?? glyphNameToUnicode(glyphName);
        if (!unicode && glyphName.includes('.')) {
            unicode = glyphNameToUnicode(glyphName.split('.')[0] ?? glyphName);
        }
        const characters = unicode ? Array.from(unicode) : [];
        if (characters.length !== 1) {
            continue;
        }
        const codePoint = characters[0]?.codePointAt(0);
        if (typeof codePoint === 'number' && codePoint > 0 && codePoint <= 0xffff) {
            cmap.set(codePoint, glyphId);
        }
    }
    return cmap;
}
function buildCmapTable(unicodeToGlyph: Map<number, number>): { table: Buffer; firstChar: number; lastChar: number } {
    const codePoints = Array.from(unicodeToGlyph.keys())
        .filter((codePoint) => codePoint > 0 && codePoint < 0xffff && (codePoint < 0xd800 || codePoint > 0xdfff))
        .sort((left, right) => left - right);
    const segments = [...codePoints.map((codePoint) => ({
            start: codePoint,
            end: codePoint,
            delta: ((unicodeToGlyph.get(codePoint) ?? 0) - codePoint) & 0xffff,
        })), { start: 0xffff, end: 0xffff, delta: 1 }];
    const segCount = segments.length;
    const searchPower = 2 ** Math.floor(Math.log2(segCount));
    const parts: Buffer[] = [
        createPdfUint16(4),
        createPdfUint16(16 + segCount * 8),
        createPdfUint16(0),
        createPdfUint16(segCount * 2),
        createPdfUint16(searchPower * 2),
        createPdfUint16(Math.floor(Math.log2(searchPower))),
        createPdfUint16(segCount * 2 - searchPower * 2),
        ...segments.map((segment) => createPdfUint16(segment.end)),
        createPdfUint16(0),
        ...segments.map((segment) => createPdfUint16(segment.start)),
        ...segments.map((segment) => createPdfUint16(segment.delta)),
        ...segments.map(() => createPdfUint16(0)),
    ];
    const format4 = Buffer.concat(parts);
    const table = Buffer.concat([
        createPdfUint16(0),
        createPdfUint16(1),
        createPdfUint16(3),
        createPdfUint16(1),
        createPdfUint32(12),
        format4,
    ]);
    return {
        table,
        firstChar: codePoints[0] ?? 32,
        lastChar: codePoints[codePoints.length - 1] ?? 126,
    };
}
function cffGlyphWidths(font: PdfFontDefinition, cffInfo: PdfCffInfo): number[] {
    return Array.from({ length: cffInfo.glyphCount }, (_, glyphId) => {
        const sourceCode = Array.from(font.encodingGlyphNames.entries()).find(([, glyphName]) => {
            const aliases = pdfCffGlyphNameAliases(glyphName);
            const cffGlyphName = cffInfo.glyphNames[glyphId] ?? '';
            return aliases.includes(cffGlyphName) || pdfCffGlyphNameAliases(cffGlyphName).includes(glyphName);
        })?.[0];
        return typeof sourceCode === 'number' ? pdfGlyphWidth(font, sourceCode) : font.defaultWidth;
    });
}
export function buildOpenTypeFromCff(cff: Buffer, font: PdfFontDefinition, descriptor: PdfDictValue | null): Buffer {
    const cffInfo = parsePdfCffInfo(cff);
    if (!cffInfo || cffInfo.glyphCount <= 0) {
        throw new Error('无法解析内嵌 CFF 字体的字形表。');
    }
    const cmap = buildCmapTable(buildCffUnicodeMap(font, cffInfo));
    const glyphWidths = cffGlyphWidths(font, cffInfo);
    const bbox = numberArray(descriptor?.entries.FontBBox) ?? [0, -200, 1000, 900];
    const ascent = numericValue(descriptor?.entries.Ascent) ?? bbox[3] ?? 900;
    const descent = numericValue(descriptor?.entries.Descent) ?? bbox[1] ?? -200;
    const weight = numericValue(descriptor?.entries.FontWeight) ?? 400;
    const advanceMax = Math.max(...glyphWidths, font.defaultWidth, 1);
    const xMax = Math.max(1, Math.round(bbox[2] ?? 1000));
    const tables: Record<string, Buffer> = {
        'CFF ': cff,
        cmap: cmap.table,
        head: Buffer.concat([
            createPdfFixed16(1),
            createPdfFixed16(1),
            createPdfUint32(0),
            createPdfUint32(0x5f0f3cf5),
            createPdfUint16(0),
            createPdfUint16(1000),
            Buffer.alloc(16),
            createPdfInt16(bbox[0] ?? 0),
            createPdfInt16(bbox[1] ?? -200),
            createPdfInt16(bbox[2] ?? 1000),
            createPdfInt16(bbox[3] ?? 900),
            createPdfUint16(0),
            createPdfUint16(8),
            createPdfInt16(2),
            createPdfInt16(0),
            createPdfInt16(0),
        ]),
        hhea: Buffer.concat([
            createPdfFixed16(1),
            createPdfInt16(ascent),
            createPdfInt16(descent),
            createPdfInt16(0),
            createPdfUint16(advanceMax),
            createPdfInt16(0),
            createPdfInt16(0),
            createPdfInt16(xMax),
            createPdfInt16(1),
            createPdfInt16(0),
            createPdfInt16(0),
            Buffer.alloc(8),
            createPdfInt16(0),
            createPdfUint16(cffInfo.glyphCount),
        ]),
        hmtx: Buffer.concat(glyphWidths.flatMap((width) => [createPdfUint16(Math.max(1, Math.round(width))), createPdfInt16(0)])),
        maxp: Buffer.concat([createPdfUint32(0x00005000), createPdfUint16(cffInfo.glyphCount)]),
        name: buildPdfNameTable(font.displayName),
        'OS/2': buildPdfOs2Table(cmap.firstChar, cmap.lastChar, glyphWidths, bbox, weight),
        post: buildPdfPostTable(),
    };
    return buildPdfSfnt(tables);
}
