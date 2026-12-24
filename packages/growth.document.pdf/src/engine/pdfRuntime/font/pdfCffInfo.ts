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
import { parsePdfCffCharset } from './pdfCffCharset.js';
import { pdfCffDictOperand, parsePdfCffDictNumbers, readPdfCffIndex, } from './pdfCffData.js';
export function parsePdfCffInfo(cff: Buffer) {
    if (cff.length < 4) {
        return null;
    }
    const headerSize = cff[2] ?? 4;
    const nameIndex = readPdfCffIndex(cff, headerSize);
    if (!nameIndex) {
        return null;
    }
    const topDictIndex = readPdfCffIndex(cff, nameIndex.endOffset);
    if (!topDictIndex) {
        return null;
    }
    const stringIndex = readPdfCffIndex(cff, topDictIndex.endOffset);
    if (!stringIndex) {
        return null;
    }
    const strings = stringIndex.objects.map((entry) => entry.toString('latin1'));
    const topDict = parsePdfCffDictNumbers(topDictIndex.objects[0] ?? Buffer.alloc(0));
    const charsetOffset = pdfCffDictOperand(topDict, '15', 0);
    const charStringsOffset = pdfCffDictOperand(topDict, '17', 0);
    if (charStringsOffset <= 0 || charStringsOffset >= cff.length) {
        return null;
    }
    const charStrings = readPdfCffIndex(cff, charStringsOffset);
    if (!charStrings) {
        return null;
    }
    const glyphCount = charStrings.objects.length;
    return {
        glyphCount,
        glyphNames: parsePdfCffCharset(cff, charsetOffset, glyphCount, strings).glyphNames,
    };
}
