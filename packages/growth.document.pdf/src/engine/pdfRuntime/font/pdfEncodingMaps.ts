// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfEncodingMaps.mjs
import { pdfArrayValue as arrayValue, pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, } from '@mokrew/document/pdf/syntax/pdfValues';
import { glyphNameToUnicode } from './pdfGlyphNames.js';
import { pdfPredefinedEncodingNames, pdfPredefinedGlyphUnicode } from './pdfStandardEncodingTables.js';

function builtInFontEncoding(objects, fontDict) {
    const baseFont = pdfNameValue(dictValue(objects, fontDict, 'BaseFont'))?.replace(/^[A-Z]{6}\+/u, '');
    if (baseFont === 'Symbol') return 'SymbolSetEncoding';
    if (baseFont === 'ZapfDingbats') return 'ZapfDingbatsEncoding';
    const subtype = pdfNameValue(dictValue(objects, fontDict, 'Subtype'));
    return subtype === 'Type1' || subtype === 'MMType1' ? 'StandardEncoding' : 'WinAnsiEncoding';
}

function textForGlyph(name) {
    return Object.hasOwn(pdfPredefinedGlyphUnicode, name) ? pdfPredefinedGlyphUnicode[name] : glyphNameToUnicode(name);
}

export function buildPdfEncodingMaps(objects, fontDict) {
    const encoding = new Map();
    const glyphNames = new Map();
    const encodingValue = dictValue(objects, fontDict, 'Encoding');
    const encodingDict = dictFromValue(encodingValue);
    const declared = pdfNameValue(encodingValue) ?? pdfNameValue(dictValue(objects, encodingDict, 'BaseEncoding'));
    const base = declared && Object.hasOwn(pdfPredefinedEncodingNames, declared) ? declared : builtInFontEncoding(objects, fontDict);
    for (const [code, glyph] of pdfPredefinedEncodingNames[base].entries()) {
        encoding.set(code, glyph ? textForGlyph(glyph) ?? '' : '');
        glyphNames.set(code, glyph || '.notdef');
    }
    if (!encodingDict) {
        return { unicode: encoding, glyphNames };
    }
    let currentCode = null;
    for (const entry of arrayValue(dictValue(objects, encodingDict, 'Differences'))) {
        if (typeof entry === 'number') {
            currentCode = Number.isInteger(entry) && entry >= 0 && entry <= 255 ? entry : null;
            continue;
        }
        if (isPdfName(entry) && currentCode !== null && currentCode <= 255) {
            encoding.set(currentCode, textForGlyph(entry.value) ?? encoding.get(currentCode));
            glyphNames.set(currentCode, entry.value);
            currentCode += 1;
        }
    }
    return { unicode: encoding, glyphNames };
}
