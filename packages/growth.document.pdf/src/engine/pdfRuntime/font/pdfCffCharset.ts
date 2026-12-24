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
import type { PdfCffCharset } from '../pdfTypes.js';
import { pdfCffSidName } from './pdfCffData.js';
export function parsePdfCffCharset(data: Buffer, offset: number, glyphCount: number, strings: string[], cidKeyed = false): PdfCffCharset {
    const glyphNames = ['.notdef'];
    const cidToGlyph = new Map<number, number>();
    cidToGlyph.set(0, 0);
    if (glyphCount <= 1) {
        return { glyphNames, cidToGlyph };
    }
    if (offset === 0 || offset === 1 || offset === 2) {
        for (let glyphId = 1; glyphId < glyphCount; glyphId += 1) {
            const name = pdfCffSidName(glyphId, strings);
            glyphNames.push(name);
            if (cidKeyed) {
                cidToGlyph.set(glyphId, glyphId);
            }
        }
        return { glyphNames, cidToGlyph };
    }
    const format = data[offset] ?? 0;
    offset += 1;
    const appendGlyph = (value: number) => {
        const glyphId = glyphNames.length;
        if (cidKeyed) {
            glyphNames.push(`cid${value}`);
            cidToGlyph.set(value, glyphId);
        }
        else {
            glyphNames.push(pdfCffSidName(value, strings));
        }
    };
    if (format === 0) {
        while (glyphNames.length < glyphCount && offset + 1 < data.length) {
            appendGlyph(data.readUInt16BE(offset));
            offset += 2;
        }
    }
    else if (format === 1 || format === 2) {
        while (glyphNames.length < glyphCount && offset + (format === 1 ? 2 : 3) < data.length) {
            const first = data.readUInt16BE(offset);
            offset += 2;
            const left = format === 1 ? (data[offset++] ?? 0) : data.readUInt16BE(offset);
            if (format === 2) {
                offset += 2;
            }
            for (let value = first; value <= first + left && glyphNames.length < glyphCount; value += 1) {
                appendGlyph(value);
            }
        }
    }
    return { glyphNames, cidToGlyph };
}
