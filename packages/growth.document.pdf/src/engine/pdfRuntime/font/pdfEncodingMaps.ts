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
import type { PdfEncodingMaps } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfArrayValue as arrayValue, pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, } from '@mokrew/document/pdf/syntax/pdfValues';
import { glyphNameToUnicode } from './pdfGlyphNames.js';
import { pdfPredefinedEncodingNames, pdfPredefinedGlyphUnicode } from './pdfStandardEncodingTables.js';

function builtInFontEncoding(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue) {
    const baseFont = pdfNameValue(dictValue(objects, fontDict, 'BaseFont'))?.replace(/^[A-Z]{6}\+/u, '');
    if (baseFont === 'Symbol') return 'SymbolSetEncoding';
    if (baseFont === 'ZapfDingbats') return 'ZapfDingbatsEncoding';
    const subtype = pdfNameValue(dictValue(objects, fontDict, 'Subtype'));
    return subtype === 'Type1' || subtype === 'MMType1' ? 'StandardEncoding' : 'WinAnsiEncoding';
}

function knownGlyph(name:string):name is keyof typeof pdfPredefinedGlyphUnicode {
    return Object.hasOwn(pdfPredefinedGlyphUnicode,name);
}
function knownEncoding(name:string):name is keyof typeof pdfPredefinedEncodingNames {
    return Object.hasOwn(pdfPredefinedEncodingNames,name);
}

function textForGlyph(name: string) {
    return knownGlyph(name) ? pdfPredefinedGlyphUnicode[name] : glyphNameToUnicode(name);
}

export function buildPdfEncodingMaps(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue, type1Encoding: Map<number, string> | undefined=undefined): PdfEncodingMaps {
    const encoding = new Map<number, string>();
    const glyphNames = new Map<number, string>();
    const encodingValue = dictValue(objects, fontDict, 'Encoding');
    const encodingDict = dictFromValue(encodingValue);
    const declared = pdfNameValue(encodingValue) ?? pdfNameValue(dictValue(objects, encodingDict, 'BaseEncoding'));
    const base = declared && knownEncoding(declared) ? declared : builtInFontEncoding(objects, fontDict);
    for (const [code, glyph] of pdfPredefinedEncodingNames[base].entries()) {
        encoding.set(code, glyph ? textForGlyph(glyph) ?? '' : '');
        glyphNames.set(code, glyph || '.notdef');
    }
    // Differences modify the embedded encoding when the dictionary omits BaseEncoding.
    if (!declared && type1Encoding?.size) {
        for (const [code,glyph] of type1Encoding) {
            encoding.set(code, textForGlyph(glyph) ?? '\uFFFD');
            glyphNames.set(code,glyph);
        }
    }
    if (!encodingDict) {
        return { unicode: encoding, glyphNames };
    }
    let currentCode: number | null = null;
    for (const entry of arrayValue(dictValue(objects, encodingDict, 'Differences'))) {
        if (typeof entry === 'number') {
            currentCode = Number.isInteger(entry) && entry >= 0 && entry <= 255 ? entry : null;
            continue;
        }
        if (isPdfName(entry) && currentCode !== null && currentCode <= 255) {
            encoding.set(currentCode, (textForGlyph(entry.value) ?? (type1Encoding ? '\uFFFD' : encoding.get(currentCode) ?? '')));
            glyphNames.set(currentCode, entry.value);
            currentCode += 1;
        }
    }
    return { unicode: encoding, glyphNames };
}
