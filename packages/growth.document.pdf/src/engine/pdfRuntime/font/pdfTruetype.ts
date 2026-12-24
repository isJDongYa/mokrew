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
import type { PdfGlyphContours, PdfTrueTypeFont, PdfTrueTypePathCommand } from '../pdfTypes.js';
import { parsePdfTrueTypeCmap } from './pdfTruetypeCmap.js';
import { parsePdfLoca, pdfSfntTableSlice, readPdfInt16, readPdfSfntTables, readPdfUInt16, readPdfUInt32, } from './pdfTruetypeReader.js';
import { parsePdfTrueTypeGlyphContours, pdfTrueTypeContoursToPath, } from './pdfTruetypeGlyphs.js';
export function parsePdfTrueTypeFont(data: Buffer): PdfTrueTypeFont | null {
    if (data.toString('ascii', 0, 4) === 'ttcf') {
        const fontCount = readPdfUInt32(data, 8);
        if (typeof fontCount !== 'number') {
            return null;
        }
        for (let index = 0; index < fontCount; index += 1) {
            const sfntOffset = readPdfUInt32(data, 12 + (index * 4));
            if (typeof sfntOffset !== 'number') {
                continue;
            }
            const font = parsePdfTrueTypeFontAt(data, sfntOffset);
            if (font) {
                return font;
            }
        }
        return null;
    }
    return parsePdfTrueTypeFontAt(data, 0);
}
function parsePdfTrueTypeFontAt(data: Buffer, sfntOffset: number): PdfTrueTypeFont | null {
    const tables = readPdfSfntTables(data, sfntOffset);
    if (!tables) {
        return null;
    }
    const head = pdfSfntTableSlice(data, tables, 'head');
    const maxp = pdfSfntTableSlice(data, tables, 'maxp');
    const loca = pdfSfntTableSlice(data, tables, 'loca');
    const glyf = pdfSfntTableSlice(data, tables, 'glyf');
    const cmap = pdfSfntTableSlice(data, tables, 'cmap');
    const hhea = pdfSfntTableSlice(data, tables, 'hhea');
    const hmtx = pdfSfntTableSlice(data, tables, 'hmtx');
    const horizontalMetrics = hhea ? readPdfUInt16(hhea, 34) : 0;
    if (!head || !maxp || !loca || !glyf) {
        return null;
    }
    const unitsPerEm = readPdfUInt16(head, 18);
    const indexToLocFormat = readPdfInt16(head, 50);
    const glyphCount = readPdfUInt16(maxp, 4);
    if (typeof unitsPerEm !== 'number'
        || typeof indexToLocFormat !== 'number'
        || typeof glyphCount !== 'number'
        || unitsPerEm <= 0) {
        return null;
    }
    const glyphOffsets = parsePdfLoca(loca, glyphCount, indexToLocFormat);
    if (!glyphOffsets) {
        return null;
    }
    const mappings = cmap ? parsePdfTrueTypeCmap(cmap) : undefined;
    const contourCache = new Map<number, PdfGlyphContours | null>();
    const pathCache = new Map<number, PdfTrueTypePathCommand[] | null>();
    return {
        unitsPerEm,
        glyphIndexForCodePoint(codePoint: number) {
            return mappings?.unicode.get(codePoint) ?? null;
        },
        glyphIndexForEncodedCode(code: number) {
            if (!Number.isInteger(code) || code < 0 || code > 255) return null;
            const encoded = mappings?.encoded;
            return encoded?.get(code) ?? encoded?.get(0xf000 | code) ?? encoded?.get(0xf100 | code) ?? encoded?.get(0xf200 | code) ?? null;
        },
        advanceWidth(glyphIndex: number) {
            if (!hmtx || !horizontalMetrics || glyphIndex < 0 || glyphIndex >= glyphCount) return null;
            return readPdfUInt16(hmtx, Math.min(glyphIndex, horizontalMetrics - 1) * 4) ?? null;
        },
        glyphPath(glyphIndex: number) {
            if (!pathCache.has(glyphIndex)) {
                const contours = parsePdfTrueTypeGlyphContours(glyf, glyphOffsets, glyphCount, glyphIndex, 0, contourCache);
                pathCache.set(glyphIndex, contours ? pdfTrueTypeContoursToPath(contours) : null);
            }
            return pathCache.get(glyphIndex) ?? null;
        },
    };
}
