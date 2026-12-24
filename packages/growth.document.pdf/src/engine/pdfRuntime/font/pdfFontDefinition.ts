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
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfFontDefinition } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { createHash } from 'node:crypto';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfFontFileStreamForDescriptor } from './pdfFontDescriptors.js';
import { pdfFontResourceId } from '../document/pdfResourceIds.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, pdfStreamFromValue as streamFromValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { cffFontForDefinition, cidToGidMapForDefinition, embeddedFontForDefinition, trueTypeFontForDefinition, type1FontForDefinition, } from './pdfEmbeddedFonts.js';
import { descendantFontForFont, pdfFontDescriptorForFont, } from './pdfFontDescriptors.js';
import { parsePdfCidDefaultVerticalMetrics, parsePdfCidVerticalMetrics, parsePdfCidWidthArray } from './pdfFontMetrics.js';
import { resolvePdfSystemFont } from './pdfSystemFonts.js';
import { buildPdfEncodingMaps, parsePdfToUnicodeCMap, } from './pdfTextEncoding.js';
import { parsePdfCidCmap } from './pdfCidCmap.js';
import { pdfAdobeCidUnicode, pdfPredefinedToUnicode } from './pdfAdobeCidUnicode.js';
import { type3CharProcsForDefinition, type3FontMatrixForDefinition, } from './pdfType3Font.js';
export { descendantFontForFont, pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor, } from './pdfFontDescriptors.js';
export { parsePdfCidWidthArray, pdfGlyphWidth } from './pdfFontMetrics.js';
export function createPdfFontDefinition(objects: Map<string, PdfIndirectObject>, resourceName: string, fontDict: PdfDictValue | null, fontRef: PdfRefValue | null = null, environmentBonds?: PdfEnvironment | undefined): PdfFontDefinition {
    const descendant = descendantFontForFont(objects, fontDict);
    const metricsDict = descendant ?? fontDict;
    const firstChar = numericValue(metricsDict?.entries.FirstChar) ?? 0;
    const widths = numberArray(dictValue(objects, metricsDict, 'Widths')) ?? [];
    const cidWidths = parsePdfCidWidthArray(dictValue(objects, metricsDict, 'W'));
    const descriptor=pdfFontDescriptorForFont(objects,fontDict);
    const defaultWidth = numericValue(dictValue(objects,metricsDict,'DW'))
        ?? numericValue(dictValue(objects,descriptor,'MissingWidth'))
        ?? 1000;
    const toUnicode = parsePdfToUnicodeCMap(streamFromValue(dictValue(objects, fontDict, 'ToUnicode')),objects,pdfPredefinedToUnicode);
    const baseFont = nameValue(dictValue(objects, fontDict, 'BaseFont')) ?? resourceName;
    const encodingValue=dictValue(objects,fontDict,'Encoding');
    const predefinedCMap=nameValue(encodingValue);
    const cidCmap=parsePdfCidCmap(objects,encodingValue);
    const writingMode=cidCmap?.writingMode ?? (predefinedCMap?.endsWith('-V') ? 1 : 0);
    const cidVerticalMetrics=parsePdfCidVerticalMetrics(dictValue(objects,metricsDict,'W2'));
    const verticalDefault=parsePdfCidDefaultVerticalMetrics(dictValue(objects,metricsDict,'DW2'));
    const declaredFont = embeddedFontForDefinition(objects, resourceName, fontDict, fontRef, baseFont);
    const subtype = nameValue(dictValue(objects, fontDict, 'Subtype'));
    const descriptorFlags = numericValue(dictValue(objects, descriptor, 'Flags')) ?? 0;
    const cidFontSubtype = nameValue(dictValue(objects, descendant, 'Subtype'));
    const collection=dictFromValue(dictValue(objects,descendant,'CIDSystemInfo'));
    const registry=dictValue(objects,collection,'Registry');
    const ordering=dictValue(objects,collection,'Ordering');
    const cidUnicode=pdfAdobeCidUnicode(registry,ordering);
    // A damaged font program need not invalidate ToUnicode, /Widths or the
    // rest of the page. Never let a local face disguise a damaged source.
    const slot=['FontFile2','FontFile','FontFile3'].find(key=>descriptor?.entries[key]!==undefined &&
        (key!=='FontFile' || ['MMType1','Type1'].includes(subtype ?? '')));
    const raw=slot ? descriptor?.entries[slot] : undefined;
    const sourceRef=isPdfRef(raw) ? [raw.objectNumber,raw.generationNumber] : undefined;
    let unreadable=false;
    const program=<T>(load: () => T | null)=>{
        try { return load(); }
        catch(error) {
            if (error && typeof error==='object' &&
                ('name' in error && error.name==='AbortError' ||
                 'code' in error && typeof error.code==='string' && error.code.startsWith('PDF_PARSE_') ||
                 'metric' in error && error.metric)) throw error;
            unreadable=true;
            return null;
        }
    };
    const embeddedTrueTypeFont = subtype === 'TrueType' || cidFontSubtype === 'CIDFontType2'
        ? program(()=>trueTypeFontForDefinition(objects, fontDict))
        : null;
    const embeddedCffFont = program(()=>cffFontForDefinition(objects, fontDict));
    const type1Font = subtype === 'Type1' || subtype === 'MMType1' ? type1FontForDefinition(objects,fontDict) : null;
    const encodingMaps = fontDict
        ? buildPdfEncodingMaps(objects, fontDict, type1Font?.encoding)
        : { unicode: new Map<number, string>(), glyphNames: new Map<number, string>() };
    const hasEmbeddedOutlineFont = Boolean(embeddedTrueTypeFont || embeddedCffFont || type1Font);
    const damaged=slot && !hasEmbeddedOutlineFont && subtype!=='Type3';
    const embeddedFont=damaged?null:declaredFont;
    const substitute = !slot && ((subtype === 'Type1' || subtype === 'TrueType') ? { descriptorFlags, base14: subtype === 'Type1' }
        : registry==='Adobe' && ordering==='Japan1' ? { ordering } : undefined);
    const systemFont = subtype !== 'Type3'
        ? resolvePdfSystemFont(baseFont, environmentBonds, undefined, substitute || undefined)
        : null;
    let programDigest: string | undefined;
    const fingerprint = () => {
        if (!hasEmbeddedOutlineFont) return systemFont?.sha256;
        if (programDigest !== undefined) return programDigest;
        const file=pdfFontFileStreamForDescriptor(objects,descriptor,fontDict);
        if (file) programDigest=createHash('sha256').update(decodePdfEmbeddedStreamData(objects,file.stream)).digest('hex');
        return programDigest;
    };
    const trueTypeFont = embeddedTrueTypeFont ?? (!hasEmbeddedOutlineFont ? systemFont?.trueTypeFont ?? null : null);
    const cffFont = embeddedCffFont ?? (!hasEmbeddedOutlineFont ? systemFont?.cffFont ?? null : null);
    const cidToGid = cidFontSubtype === 'CIDFontType2'
        ? cidToGidMapForDefinition(objects, descendant)
        : null;
    return {
        resourceName,
        ...(subtype==='Type0' && fontDict?.entries.MokrewShaped===1 ? {shaped:true} : {}),
        ...(slot && { program: {slot,...(sourceRef !== undefined && { sourceRef }),...optionalField('format', embeddedTrueTypeFont?'TrueType':embeddedCffFont?'CFF':type1Font?'Type1':undefined),
            ...(damaged?{issue:unreadable?'unreadable-program':'invalid-or-unsupported-program'}:{})} }),
        resourceId: embeddedFont?.resourceId ?? pdfFontResourceId(resourceName, fontRef),
        displayName: baseFont,
        renderFontName: embeddedFont?.fontFamily ?? baseFont,
        firstChar,
        widths,
        cidWidths,
        defaultWidth,
        ascent: numericValue(dictValue(objects,descriptor,'Ascent')) ?? 800,
        descent: numericValue(dictValue(objects,descriptor,'Descent')) ?? -200,
        // Markup must cover descenders even when a standard font has no
        // descriptor. Keep this fallback separate from caret and layout metrics.
        markupBounds: [numericValue(dictValue(objects,descriptor,'Ascent')) ?? 800,
            numericValue(dictValue(objects,descriptor,'Descent')) ?? -250],
        toUnicode,
        encoding: encodingMaps.unicode,
        encodingGlyphNames: encodingMaps.glyphNames,
        predefinedCMap,
        cidCmap,
        writingMode,
        cidVerticalMetrics,
        verticalDefault,
        subtype,
        hasEncoding: fontDict?.entries.Encoding !== undefined,
        symbolic: (descriptorFlags & 4) !== 0,
        cidFontSubtype,
        ...(collection && { cidCollection: {registry,ordering} }),
        ...(cidUnicode !== undefined && { cidUnicode }),
        type3FontMatrix: subtype === 'Type3' ? type3FontMatrixForDefinition(fontDict) : [0.001, 0, 0, 0.001, 0, 0],
        type3Resources: subtype === 'Type3' ? dictFromValue(dictValue(objects, fontDict, 'Resources')) : null,
        type3CharProcs: subtype === 'Type3' ? type3CharProcsForDefinition(objects, fontDict) : new Map<string, { stream: PdfStreamValue; reference?: PdfRefValue; }>(),
        trueTypeFont,
        cffFont,
        type1Font,
        fallbackTrueTypeFont: hasEmbeddedOutlineFont ? systemFont?.trueTypeFont ?? null : null,
        fallbackCffFont: hasEmbeddedOutlineFont ? systemFont?.cffFont ?? null : null,
        fingerprint,
        standardOutline: !!systemFont?.packaged && !hasEmbeddedOutlineFont,
        ...optionalField('matchedFamily', hasEmbeddedOutlineFont ? baseFont : systemFont?.substituteName),
        fontSource: hasEmbeddedOutlineFont ? 'embedded' : systemFont?.source ?? null,
        fontSubstitution: !hasEmbeddedOutlineFont && systemFont?.source === 'system-substitute'
            ? { requestedName: systemFont.requestedName, substituteName: systemFont.substituteName }
            : null,
        cidToGid,
        embeddedFont,
    };
}
