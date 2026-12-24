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
import type { PdfDecodedGlyph, PdfDecodedTextRun, PdfFontDefinition, PdfTextState } from '../pdfTypes.js';
import { pdfGlyphVerticalMetrics, pdfGlyphWidth } from './pdfFontMetrics.js';
import { readPdfCmapCode } from './pdfCidCmap.js';
import { decodePdfTextBytes, glyphNameCandidatesForUnicode, pdfTextHexKeyFromBytes, winAnsiCharacter, winAnsiGlyphName, } from './pdfTextEncoding.js';
import { decodePdfPredefinedCMapCharacter } from './pdfPredefinedCmaps.js';
function codePointFromBytes(bytes: number[]): number {
    return bytes.reduce((value, byte) => value * 256 + byte, 0);
}
function mostlyNonPrintableText(value: string): boolean {
    if (!value) {
        return false;
    }
    let nonPrintable = 0;
    let printable = 0;
    for (const char of value) {
        const code = char.codePointAt(0) ?? 0;
        if (code === 0 || (code < 32 && char !== '\n' && char !== '\r' && char !== '\t')) {
            nonPrintable += 1;
        }
        else {
            printable += 1;
        }
    }
    return nonPrintable > 0 && nonPrintable >= printable;
}
function trueTypeGlyphIndexForText(font: PdfFontDefinition, decoded: string | undefined, code: number): number | null {
    if (!font.trueTypeFont) {
        return null;
    }
    if (font.fontSource==='embedded' && font.cidToGid) {
        return font.cidToGid==='identity' ? code : font.cidToGid.get(code) ?? 0;
    }
    if (font.subtype === 'TrueType' && font.fontSource === 'embedded') {
        // ToUnicode describes the text represented by a glyph, potentially
        // several Unicode scalars. Paint the glyph selected by the font's
        // own PDF encoding even when extraction maps it to a different word.
        if (font.symbolic || !font.hasEncoding) {
            const encoded = font.trueTypeFont.glyphIndexForEncodedCode?.(code) ?? null;
            if (encoded !== null) return encoded;
        } else {
            const mapped = font.encoding.get(code);
            if (mapped && Array.from(mapped).length===1) {
                const point=mapped.codePointAt(0);
                const glyph = point===undefined ? null : font.trueTypeFont.glyphIndexForCodePoint(point);
                if (glyph !== null) return glyph;
            }
        }
    }
    if (!decoded) return null;
    const codePoint = decoded.codePointAt(0);
    if (typeof codePoint !== 'number') {
        return null;
    }
    return font.trueTypeFont.glyphIndexForCodePoint(codePoint);
}
function cffGlyphIndexForText(font: PdfFontDefinition, glyphName: string, decoded: string, code: number): number | null {
    if (!font.cffFont) {
        return null;
    }
    if (font.cidFontSubtype === 'CIDFontType0') {
        if (font.fontSource!=='embedded') {
            const source=font.cidCollection;
            const target=font.cffFont.collection;
            if (source && target && source.registry===target.registry && source.ordering===target.ordering) {
                const glyphIndex = font.cffFont.lookupCollectionCid?.(code) ?? null;
                if (glyphIndex !== null) return glyphIndex;
            }
            const point=decoded?.codePointAt(0);
            return point === undefined ? null : font.cffFont.glyphIndexForCodePoint?.(point) ?? null;
        }
        return font.cffFont.glyphIndexForCid(code);
    }
    return font.cffFont.glyphIndexForGlyphName(glyphName);
}
function glyphNameForDecodedText(font: PdfFontDefinition, code: number, firstByte: number, decoded: string): string {
    const encodedGlyphName = font.encodingGlyphNames.get(code) ?? winAnsiGlyphName(firstByte);
    if (font.type1Font || encodedGlyphName !== '.notdef') {
        return encodedGlyphName;
    }
    return glyphNameCandidatesForUnicode(decoded)[0] ?? encodedGlyphName;
}
function cffGlyphIndexCandidatesForText(font: PdfFontDefinition, glyphName: string, decoded: string, code: number): number | null {
    const primary = cffGlyphIndexForText(font, glyphName, decoded, code);
    if (typeof primary === 'number') {
        return primary;
    }
    if (!font.cffFont || font.cidFontSubtype === 'CIDFontType0') {
        return null;
    }
    for (const candidate of glyphNameCandidatesForUnicode(decoded)) {
        const glyphIndex = font.cffFont.glyphIndexForGlyphName(candidate);
        if (typeof glyphIndex === 'number') {
            return glyphIndex;
        }
    }
    return null;
}
export function decodeAndMeasurePdfText(value: string, font: PdfFontDefinition, state: Pick<PdfTextState,'fontSize'|'horizontalScale'|'charSpacing'|'wordSpacing'>): PdfDecodedTextRun {
    const bytes = decodePdfTextBytes(value);
    let text = '';
    let advance = 0;
    const glyphs: PdfDecodedGlyph[] = [];
    const vertical=font.writingMode===1;
    // In a simple font the content codes are one byte, even when an older
    // producer supplied a ToUnicode codespace copied from a CID font.
    const composite=font.subtype==='Type0';
    const cidCmap=composite ? font.cidCmap : undefined;
    const predefinedCMap=composite ? font.predefinedCMap : undefined;
    for (let index=0;index<bytes.length;){
        let entry: ReturnType<typeof readPdfCmapCode> | import('../pdfTypes.js').PdfPredefinedCMapCharacter | undefined;
        let cid: number | undefined;
        let fallback: string | undefined;
        if (cidCmap) {
            entry=readPdfCmapCode(cidCmap.spaces,bytes,index);
            if (entry) {
                cid=cidCmap.map(entry.code,entry.consumed);
                if (predefinedCMap==='UniGB-UCS2-H' || predefinedCMap==='UniGB-UCS2-V') fallback=String.fromCharCode(entry.code);
            }
        }
        else if (predefinedCMap) {
            const character=decodePdfPredefinedCMapCharacter(predefinedCMap,bytes,index);
            entry=character;
            if (character) {
                cid=character.code;
                if (!predefinedCMap.startsWith('Identity-') || !font.toUnicode) fallback=character.text;
            }
        }
        if (!entry && composite && font.toUnicode) {
            entry=readPdfCmapCode(font.toUnicode.spaces,bytes,index);
            if (!entry) {
                for(let size=Math.min(font.toUnicode.maxCodeBytes,bytes.length-index);size>=1;size--){
                    const codeBytes=bytes.slice(index,index+size);
                    if(font.toUnicode.get(pdfTextHexKeyFromBytes(codeBytes))!==undefined){
                        entry={code:codePointFromBytes(codeBytes),codeBytes,consumed:size};
                        break;
                    }
                }
            }
        }
        const codeBytes=entry?.codeBytes ?? [bytes[index]??0];
        const consumed=entry?.consumed ?? 1;
        const code: number | undefined=entry?.code ?? codePointFromBytes(codeBytes);
        const sourceHex=pdfTextHexKeyFromBytes(codeBytes);
        const unicode=font.toUnicode?.get(sourceHex);
        const encoded=font.encoding.get(code);
        const glyphCode=cidCmap ? (cid ?? 0) : (cid ?? code);
        const identity=predefinedCMap==='Identity-H' || predefinedCMap==='Identity-V';
        const collectionText=font.cidUnicode && (cid!==undefined || identity) ? font.cidUnicode(glyphCode) : undefined;
        const mapped=unicode ?? (identity && font.cidUnicode ? collectionText : fallback ?? collectionText) ?? (composite ? undefined : encoded);
        const decoded: string | undefined=mapped ?? (composite ? '�' : winAnsiCharacter(codeBytes[0]??0));
        const conflict=font.toUnicode?.conflict?.(sourceHex)===true;
        const reliable=!conflict && mapped!==undefined && !!mapped && !/[\uFFFD\uD800-\uDFFF]/u.test(mapped);
        const mapping=unicode!==undefined?'ToUnicode'
            : collectionText!==undefined && (identity && font.cidUnicode || fallback===undefined) ? 'CID-collection'
            : fallback!==undefined?'predefined-CMap':mapped!==undefined?'encoding':'unmapped';
        const width=pdfGlyphWidth(font,glyphCode,decoded);
        const horizontal=state.horizontalScale/100;
        const [verticalWidth,originX,originY]=vertical ? pdfGlyphVerticalMetrics(font,glyphCode,width) : [0,0,0];
        const glyphWidth=width*state.fontSize*horizontal/1000;
        const spacing=state.charSpacing+(consumed===1 && code===32 ? state.wordSpacing : 0);
        const glyphAdvance=vertical ? verticalWidth*state.fontSize/1000+spacing : glyphWidth+spacing*horizontal;
        const glyphName=glyphNameForDecodedText(font,code,codeBytes[0]??0,decoded);
        const type1Index=font.type1Font?.glyphIndexForGlyphName(glyphName);
        advance+=glyphAdvance;
        text+=decoded;
        glyphs.push({
            text:decoded,code,codeBytes,...(cid !== undefined && { cid }),sourceHex,unicodeMapped:reliable,mapping,conflict,
            ...(font.type1Font ? {...(type1Index !== undefined && { type1Index }),missingGlyph:glyphName==='.notdef' || type1Index==null} : {}),
            glyphName,glyphIndex:trueTypeGlyphIndexForText(font,decoded,glyphCode),
            cffGlyphIndex:cffGlyphIndexCandidatesForText(font,glyphName,decoded,glyphCode),
            advance:glyphAdvance,width:glyphWidth,
            ...(vertical ? {origin:[-originX*state.fontSize*horizontal/1000,-originY*state.fontSize/1000]} : {}),
        });
        index+=consumed;
    }
    if (!font.toUnicode && font.subtype === 'Type3' && mostlyNonPrintableText(text)) {
        text = '';
        for (const glyph of glyphs) {
            glyph.unicodeMapped=false;
            glyph.mapping='type3-recovery';
            glyph.text = glyph.codeBytes.map((byte) => winAnsiCharacter(byte)).join('');
            text += glyph.text;
        }
    }
    return { text, advance, glyphs, vertical };
}
export function isPdfLigature(glyph: {text: string}) {
    return Array.from(glyph.text).length > 1 || /[\uFB00-\uFB06]/u.test(glyph.text);
}
export function pdfNativeTextEditRestriction(font: PdfFontDefinition, decoded: PdfDecodedTextRun, mode: number) {
    if(font.program?.issue) return 'unreadable-font-program';
    if (mode >= 4) return 'text-clip';
    if (mode === 3) return 'invisible';
    // Variable-length or ambiguous writing maps cannot be reversed safely.
    if (decoded.vertical && (font.predefinedCMap!=='Identity-V' || (!font.toUnicode && !font.cidUnicode) ||
        decoded.glyphs.some(g=>g.codeBytes.length!==2 || !(g.advance<0) ||
            !['ToUnicode','CID-collection'].includes(g.mapping ?? '')))) return 'vertical';
    if (font.shaped) return 'shaped-cluster';
    if (font.subtype === 'Type3') return 'type3';
    if (decoded.glyphs.some(glyph => glyph.conflict)) return 'conflicting-map';
    if (decoded.glyphs.some(glyph => !glyph.unicodeMapped)) return 'unmapped';
    if (decoded.glyphs.some(glyph=>glyph.missingGlyph)) return 'missing-glyph';
    if (decoded.glyphs.some(isPdfLigature)) {
        return 'ligature';
    }
    return undefined;
}
export function pdfTextRenderingModePaints(mode: number): boolean {
    return mode === 0 || mode === 1 || mode === 2 || mode === 4 || mode === 5 || mode === 6;
}
export function pdfTextRenderingModeCanUseGlyphPaths(mode: number): boolean {
    return mode >= 0 && mode <= 7;
}
