// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfCff.mjs
import { appendPdfCffGlyphPath } from './pdfCffCharstring.js';
import { pdfCffGlyphNameAliases } from './pdfCffData.js';
import { parsePdfCffData } from './pdfCffParser.js';
export function parsePdfCffFont(data) {
    const parsed = parsePdfCffData(data);
    if (!parsed) {
        return null;
    }
    const glyphByName = new Map();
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
    const pathCache = new Map();
    return {
        unitsPerEm: 1000,
        postScriptName: parsed.postScriptName,
        collection: parsed.collection,
        lookupCollectionCid(cid) { return parsed.cidToGlyph.get(cid) ?? null; },
        glyphIndexForGlyphName(glyphName) {
            return pdfCffGlyphNameAliases(glyphName)
                .map((alias) => glyphByName.get(alias))
                .find((entry) => typeof entry === 'number') ?? null;
        },
        glyphIndexForCid(cid) {
            const glyph = parsed.cidToGlyph.get(cid);
            if (typeof glyph === 'number') {
                return glyph;
            }
            return cid >= 0 && cid < parsed.charStrings.length ? cid : null;
        },
        glyphPath(glyphIndex) {
            if (!pathCache.has(glyphIndex)) {
                pathCache.set(glyphIndex, appendPdfCffGlyphPath(parsed, glyphIndex));
            }
            return pathCache.get(glyphIndex) ?? null;
        },
    };
}
