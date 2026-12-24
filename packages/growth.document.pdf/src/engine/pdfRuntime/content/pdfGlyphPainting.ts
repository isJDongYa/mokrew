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
import type {
  PdfDecodedGlyph, PdfFontDefinition, PdfGlyphPaintingParams, PdfGlyphPathCommand, PdfMatrix,
  PdfOutlineGlyphPaintingParams, PdfOutlineGlyphSource, PdfRenderOpSnapshot,
} from '../pdfTypes.js';
import { pdfTextRenderingModeCanUseGlyphPaths, } from '../font/pdfTextRun.js';
import { glyphNameCandidatesForUnicode, } from '../font/pdfTextEncoding.js';
import { multiplyPdfMatrix as multiplyMatrix, } from '../geometry/pdfGeometry.js';
function glyphRequiresVisibleOutline(text: string): boolean {
    if (text.trim().length === 0) {
        return false;
    }
    return Array.from(text).some((char) => {
        const codePoint = char.codePointAt(0) ?? 0;
        return codePoint >= 32 && !(codePoint >= 0x7f && codePoint <= 0x9f);
    });
}
function appendPdfOutlineGlyphs({ renderOps, font, decoded, textState, textMatrix, outline, addGlyphPathResource, traceOutline }: PdfOutlineGlyphPaintingParams): boolean {
    const paints = textState.renderingMode !== 3 && pdfTextRenderingModeCanUseGlyphPaths(textState.renderingMode);
    if (decoded.glyphs.length === 0 || (!paints && !traceOutline)) {
        return false;
    }
    let missingGlyph = false;
    let renderedGlyph = false;
    let mappedGlyph = false;
    let requiredGlyphs = 0;
    let glyphTextMatrix = [...textMatrix];
    const glyphRun: Extract<PdfRenderOpSnapshot, { type: 'showGlyphRun' }> = {
        type: 'showGlyphRun',
        renderingMode: textState.renderingMode,
        glyphs: [],
        ...(font.standardOutline && font.cffFont ? {standardEm:font.cffFont.unitsPerEm} : {}),
    };
    const fontScaleMatrix: PdfMatrix = [
        textState.fontSize * (textState.horizontalScale / 100),
        0,
        0,
        textState.fontSize,
        0,
        0,
    ];
    for (const [index, glyph] of decoded.glyphs.entries()) {
        const requiresOutline = glyphRequiresVisibleOutline(glyph.text);
        if (requiresOutline) {
            requiredGlyphs += 1;
        }
        const glyphOutline = outline(glyph);
        if (!glyphOutline && requiresOutline) {
            missingGlyph = true;
        }
        const path = glyphOutline?.path ?? null;
        if (requiresOutline && !path) {
            missingGlyph = true;
        }
        if (glyphOutline && path) {
            mappedGlyph = true;
        }
        if (glyphOutline && path && path.length > 0) {
            renderedGlyph = true;
            const fontMatrix: PdfMatrix = [
                1 / glyphOutline.source.unitsPerEm,
                0,
                0,
                1 / glyphOutline.source.unitsPerEm,
                0,
                0,
            ];
            const [offsetX,offsetY]=glyph.origin ?? [0,0];
            const textRenderingMatrix = offsetX===0 && offsetY+textState.textRise===0 ? glyphTextMatrix
                : multiplyMatrix(glyphTextMatrix,[1,0,0,1,offsetX,offsetY+textState.textRise]);
            const transform = multiplyMatrix(multiplyMatrix(textRenderingMatrix, fontScaleMatrix), fontMatrix);
            traceOutline?.(index, path, transform, glyphOutline.sourceKey, glyphOutline.glyphIndex);
            if (paints) {
                const glyphIndex = addGlyphPathResource({
                    fontResourceId: font.resourceId ?? `pdf-font-name:${encodeURIComponent(font.resourceName)}`,
                    sourceKey: glyphOutline.sourceKey,
                    glyphIndex: glyphOutline.glyphIndex,
                    unitsPerEm: glyphOutline.source.unitsPerEm,
                    path,
                });
                glyphRun.glyphs.push(glyphIndex, ...transform);
            }
        }
        glyphTextMatrix = multiplyMatrix(glyphTextMatrix, [1, 0, 0, 1, decoded.vertical ? 0 : glyph.advance, decoded.vertical ? glyph.advance : 0]);
    }
    if (glyphRun.glyphs.length > 0) {
        renderOps.push(glyphRun);
    }
    return paints && !missingGlyph && (renderedGlyph || mappedGlyph || requiredGlyphs === 0);
}
function firstPathBackedOutline(candidates: Array<{ source: PdfOutlineGlyphSource | null; sourceKey: string; glyphIndex: number | null }>): { path: PdfGlyphPathCommand[]; source: PdfOutlineGlyphSource; sourceKey: string; glyphIndex: number } | null {
    for (const candidate of candidates) {
        const source = candidate.source;
        const glyphIndex = candidate.glyphIndex;
        if (!source || typeof glyphIndex !== 'number') {
            continue;
        }
        const path = source.glyphPath(glyphIndex);
        if (path && (path.length > 0 || glyphIndex !== 0)) {
            return { path, source, sourceKey: candidate.sourceKey, glyphIndex };
        }
    }
    return null;
}
function fallbackTrueTypeGlyphIndex(font: PdfFontDefinition, glyph: PdfDecodedGlyph): number | null {
    const fallback = font.fallbackTrueTypeFont;
    const codePoint = Array.from(glyph.text)[0]?.codePointAt(0);
    return fallback && typeof codePoint === 'number'
        ? fallback.glyphIndexForCodePoint(codePoint)
        : null;
}
function fallbackCffGlyphIndex(font: PdfFontDefinition, glyph: PdfDecodedGlyph): number | null {
    const fallback = font.fallbackCffFont;
    if (!fallback) {
        return null;
    }
    for (const name of [glyph.glyphName, ...glyphNameCandidatesForUnicode(glyph.text)]) {
        const glyphIndex = fallback.glyphIndexForGlyphName(name);
        if (typeof glyphIndex === 'number') {
            return glyphIndex;
        }
    }
    return null;
}
export function appendPdfFontGlyphs(params: PdfGlyphPaintingParams): boolean {
    const substituted = params.font.fontSource === 'system-substitute';
    return appendPdfOutlineGlyphs({
        ...params,
        outline: (glyph) => firstPathBackedOutline([
            { source: params.font.trueTypeFont, sourceKey: substituted ? 'fallback-truetype' : 'embedded-truetype', glyphIndex: glyph.glyphIndex },
            { source: params.font.cffFont, sourceKey: substituted ? 'fallback-cff' : 'embedded-cff', glyphIndex: glyph.cffGlyphIndex },
            { source: params.font.type1Font ?? null, sourceKey: 'embedded-type1', glyphIndex: params.font.type1Font?.glyphIndexForGlyphName(glyph.glyphName) ?? null },
            { source: params.font.fallbackTrueTypeFont, sourceKey: 'fallback-truetype', glyphIndex: fallbackTrueTypeGlyphIndex(params.font, glyph) },
            { source: params.font.fallbackCffFont, sourceKey: 'fallback-cff', glyphIndex: fallbackCffGlyphIndex(params.font, glyph) },
        ]),
    });
}
