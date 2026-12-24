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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import type { ParsedPdfCffFont, PdfCffDictEntry, PdfCffPrivateData } from '../pdfTypes.js';
import { parsePdfCffCharset } from './pdfCffCharset.js';
import { pdfCffDictEntry, pdfCffDictOperand, parsePdfCffDictNumbers, readPdfCffIndex, } from './pdfCffData.js';
function parsePrivateData(data: Buffer, offset: number, size: number): PdfCffPrivateData {
    if (offset <= 0 || size <= 0 || offset + size > data.length) {
        return { defaultWidthX: 1000, nominalWidthX: 0, localSubrs: [] };
    }
    const privateBytes = data.subarray(offset, offset + size);
    const entries = parsePdfCffDictNumbers(privateBytes);
    const defaultWidthX = pdfCffDictOperand(entries, '20', 1000);
    const nominalWidthX = pdfCffDictOperand(entries, '21', 0);
    const subrsOffset = pdfCffDictOperand(entries, '19', -1);
    const subrs = subrsOffset >= 0 ? readPdfCffIndex(data, offset + subrsOffset) : null;
    return {
        defaultWidthX,
        nominalWidthX,
        localSubrs: subrs?.objects ?? [],
    };
}
function parsePrivateFromDict(data: Buffer, entries: PdfCffDictEntry[]): PdfCffPrivateData {
    const privateEntry = pdfCffDictEntry(entries, '18');
    const operands = privateEntry?.operands ?? [];
    const size = operands[operands.length - 2] ?? 0;
    const offset = operands[operands.length - 1] ?? 0;
    return parsePrivateData(data, offset, size);
}
function parseFdSelect(data: Buffer, offset: number, glyphCount: number): number[] {
    const fdSelect = Array.from({ length: glyphCount }, () => 0);
    if (offset <= 0 || offset >= data.length) {
        return fdSelect;
    }
    const format = data[offset] ?? 0;
    offset += 1;
    if (format === 0) {
        for (let glyph = 0; glyph < glyphCount && offset < data.length; glyph += 1) {
            fdSelect[glyph] = data[offset++] ?? 0;
        }
    }
    else if (format === 3 && offset + 2 <= data.length) {
        const rangeCount = data.readUInt16BE(offset);
        offset += 2;
        const ranges: Array<{ first: number; fd: number }> = [];
        for (let index = 0; index < rangeCount && offset + 3 <= data.length; index += 1) {
            ranges.push({ first: data.readUInt16BE(offset), fd: data[offset + 2] ?? 0 });
            offset += 3;
        }
        const sentinel = offset + 2 <= data.length ? data.readUInt16BE(offset) : glyphCount;
        for (let index = 0; index < ranges.length; index += 1) {
            const range = itemAt(ranges, index);
            const next = ranges[index + 1]?.first ?? sentinel;
            for (let glyph = range.first; glyph < next && glyph < glyphCount; glyph += 1) {
                fdSelect[glyph] = range.fd;
            }
        }
    }
    return fdSelect;
}
export function parsePdfCffData(data: Buffer): ParsedPdfCffFont | null {
    if (data.length < 4) {
        return null;
    }
    const headerSize = data[2] ?? 4;
    const nameIndex = readPdfCffIndex(data, headerSize);
    if (!nameIndex) {
        return null;
    }
    const topDictIndex = readPdfCffIndex(data, nameIndex.endOffset);
    if (!topDictIndex) {
        return null;
    }
    const stringIndex = readPdfCffIndex(data, topDictIndex.endOffset);
    if (!stringIndex) {
        return null;
    }
    const globalSubrIndex = readPdfCffIndex(data, stringIndex.endOffset);
    if (!globalSubrIndex) {
        return null;
    }
    const strings = stringIndex.objects.map((entry) => entry.toString('latin1'));
    const topDict = parsePdfCffDictNumbers(topDictIndex.objects[0] ?? Buffer.alloc(0));
    const charsetOffset = pdfCffDictOperand(topDict, '15', 0);
    const charStringsOffset = pdfCffDictOperand(topDict, '17', 0);
    if (charStringsOffset <= 0 || charStringsOffset >= data.length) {
        return null;
    }
    const charStrings = readPdfCffIndex(data, charStringsOffset);
    if (!charStrings) {
        return null;
    }
    const glyphCount = charStrings.objects.length;
    const ros = pdfCffDictEntry(topDict, '12 30')?.operands;
    const cidKeyed = Boolean(ros);
    const charset = parsePdfCffCharset(data, charsetOffset, glyphCount, strings, cidKeyed);
    const privateData = parsePrivateFromDict(data, topDict);
    const fdArrayOffset = pdfCffDictOperand(topDict, '12 36', 0);
    const fdArray = fdArrayOffset > 0 ? readPdfCffIndex(data, fdArrayOffset) : null;
    const fdLocalSubrs = (fdArray?.objects ?? []).map((fdDict) => {
        const fdEntries = parsePdfCffDictNumbers(fdDict);
        return parsePrivateFromDict(data, fdEntries).localSubrs;
    });
    const fdSelect = parseFdSelect(data, pdfCffDictOperand(topDict, '12 37', 0), glyphCount);
    return omitUndefined({
        postScriptName: nameIndex.objects[0]?.toString('latin1'),
        collection: ros && omitUndefined({ registry:strings[itemAt(ros, 0)-391], ordering:strings[itemAt(ros, 1)-391], supplement:ros[2] }),
        glyphNames: charset.glyphNames,
        cidToGlyph: charset.cidToGlyph,
        charStrings: charStrings.objects,
        globalSubrs: globalSubrIndex.objects,
        privateData,
        fdLocalSubrs,
        fdSelect,
    });
}
