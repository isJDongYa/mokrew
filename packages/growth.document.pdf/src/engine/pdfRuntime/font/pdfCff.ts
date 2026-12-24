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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfCffFont, PdfCffPathCommand } from '../pdfTypes.js';
import { appendPdfCffGlyphPath } from './pdfCffCharstring.js';
import { pdfCffGlyphNameAliases } from './pdfCffData.js';
import { parsePdfCffData } from './pdfCffParser.js';
export function parsePdfCffFont(data: Buffer): PdfCffFont | null {
    const parsed = parsePdfCffData(data);
    if (!parsed) {
        return null;
    }
    const glyphByName = new Map<string, number>();
    // Resolve exact charset entries before any suffix-stripped aliases.
    // An early alternate (for example l.alt) must not shadow a later l.
    parsed.glyphNames.forEach((name, index) => {
        if (!glyphByName.has(name)) glyphByName.set(name, index);
    });
    parsed.glyphNames.forEach((name, index) => {
        for (const alias of pdfCffGlyphNameAliases(name)) {
            if (!glyphByName.has(alias)) {
                glyphByName.set(alias, index);
            }
        }
    });
    const pathCache = new Map<number, PdfCffPathCommand[] | null>();
    return {
        unitsPerEm: 1000,
        ...optionalField('postScriptName', parsed.postScriptName),
        ...optionalField('collection', parsed.collection),
        lookupCollectionCid(cid: number) { return parsed.cidToGlyph.get(cid) ?? null; },
        glyphIndexForGlyphName(glyphName: string) {
            return pdfCffGlyphNameAliases(glyphName)
                .map((alias) => glyphByName.get(alias))
                .find((entry) => typeof entry === 'number') ?? null;
        },
        glyphIndexForCid(cid: number) {
            const glyph = parsed.cidToGlyph.get(cid);
            if (typeof glyph === 'number') {
                return glyph;
            }
            return cid >= 0 && cid < parsed.charStrings.length ? cid : null;
        },
        glyphPath(glyphIndex: number) {
            if (!pathCache.has(glyphIndex)) {
                pathCache.set(glyphIndex, appendPdfCffGlyphPath(parsed, glyphIndex));
            }
            return pathCache.get(glyphIndex) ?? null;
        },
    };
}
