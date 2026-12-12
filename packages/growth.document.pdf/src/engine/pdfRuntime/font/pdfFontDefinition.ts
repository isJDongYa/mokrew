// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfFontDefinition.mjs
import { pdfFontResourceId } from '../document/pdfResourceIds.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, pdfStreamFromValue as streamFromValue, } from '../syntax/pdfValueAccessors.js';
import { cffFontForDefinition, cidToGidMapForDefinition, embeddedFontForDefinition, trueTypeFontForDefinition, type1FontForDefinition, } from './pdfEmbeddedFonts.js';
import { descendantFontForFont, pdfFontDescriptorForFont, } from './pdfFontDescriptors.js';
import { parsePdfCidDefaultVerticalMetrics, parsePdfCidVerticalMetrics, parsePdfCidWidthArray } from './pdfFontMetrics.js';
import { resolvePdfSystemFont } from './pdfSystemFonts.js';
import { buildPdfEncodingMaps, glyphNameToUnicode, parsePdfToUnicodeCMap, } from './pdfTextEncoding.js';
import { parsePdfCidCmap } from './pdfCidCmap.js';
import { pdfAdobeCidUnicode, pdfPredefinedToUnicode } from './pdfAdobeCidUnicode.js';
import { type3CharProcsForDefinition, type3FontMatrixForDefinition, } from './pdfType3Font.js';
export { descendantFontForFont, pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor, } from './pdfFontDescriptors.js';
export { parsePdfCidWidthArray, pdfGlyphWidth } from './pdfFontMetrics.js';
export function createPdfFontDefinition(objects, resourceName, fontDict, fontRef = null, environmentBonds) {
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
    const encodingMaps = fontDict
        ? buildPdfEncodingMaps(objects, fontDict)
        : { unicode: new Map(), glyphNames: new Map() };
    const embeddedFont = embeddedFontForDefinition(objects, resourceName, fontDict, fontRef, baseFont);
    const subtype = nameValue(dictValue(objects, fontDict, 'Subtype'));
    const descriptorFlags = numericValue(dictValue(objects, descriptor, 'Flags')) ?? 0;
    const cidFontSubtype = nameValue(dictValue(objects, descendant, 'Subtype'));
    const collection=dictFromValue(dictValue(objects,descendant,'CIDSystemInfo'));
    const registry=dictValue(objects,collection,'Registry');
    const ordering=dictValue(objects,collection,'Ordering');
    const cidUnicode=pdfAdobeCidUnicode(registry,ordering);
    const embeddedTrueTypeFont = subtype === 'TrueType' || cidFontSubtype === 'CIDFontType2'
        ? trueTypeFontForDefinition(objects, fontDict)
        : null;
    const embeddedCffFont = cffFontForDefinition(objects, fontDict);
    const type1Font = subtype === 'Type1' || subtype === 'MMType1' ? type1FontForDefinition(objects,fontDict) : null;
    if (type1Font && !fontDict?.entries.Encoding && type1Font.encoding.size) {
        for (const [code,name] of type1Font.encoding) {
            encodingMaps.glyphNames.set(code,name);
            const unicode = glyphNameToUnicode(name);
            if (unicode) encodingMaps.unicode.set(code,unicode);
        }
    }
    const substitute = !embeddedFont && ((subtype === 'Type1' || subtype === 'TrueType') ? { descriptorFlags }
        : registry==='Adobe' && ordering==='Japan1' ? { ordering } : undefined);
    const systemFont = subtype !== 'Type3'
        ? resolvePdfSystemFont(baseFont, environmentBonds, undefined, substitute)
        : null;
    const hasEmbeddedOutlineFont = Boolean(embeddedTrueTypeFont || embeddedCffFont || type1Font);
    const trueTypeFont = embeddedTrueTypeFont ?? (!hasEmbeddedOutlineFont ? systemFont?.trueTypeFont ?? null : null);
    const cffFont = embeddedCffFont ?? (!hasEmbeddedOutlineFont ? systemFont?.cffFont ?? null : null);
    const cidToGid = cidFontSubtype === 'CIDFontType2'
        ? cidToGidMapForDefinition(objects, descendant)
        : null;
    return {
        resourceName,
        resourceId: embeddedFont?.resourceId ?? pdfFontResourceId(resourceName, fontRef),
        displayName: baseFont,
        renderFontName: embeddedFont?.fontFamily ?? baseFont,
        firstChar,
        widths,
        cidWidths,
        defaultWidth,
        ascent: numericValue(dictValue(objects,descriptor,'Ascent')) ?? 800,
        descent: numericValue(dictValue(objects,descriptor,'Descent')) ?? -200,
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
        cidCollection: collection ? {registry,ordering} : undefined,
        cidUnicode,
        type3FontMatrix: subtype === 'Type3' ? type3FontMatrixForDefinition(fontDict) : [0.001, 0, 0, 0.001, 0, 0],
        type3Resources: subtype === 'Type3' ? dictFromValue(dictValue(objects, fontDict, 'Resources')) : null,
        type3CharProcs: subtype === 'Type3' ? type3CharProcsForDefinition(objects, fontDict) : new Map(),
        trueTypeFont,
        cffFont,
        type1Font,
        fallbackTrueTypeFont: hasEmbeddedOutlineFont ? systemFont?.trueTypeFont ?? null : null,
        fallbackCffFont: hasEmbeddedOutlineFont ? systemFont?.cffFont ?? null : null,
        fontSource: hasEmbeddedOutlineFont ? 'embedded' : systemFont?.source ?? null,
        fontSubstitution: !hasEmbeddedOutlineFont && systemFont?.source === 'system-substitute'
            ? { requestedName: systemFont.requestedName, substituteName: systemFont.substituteName }
            : null,
        cidToGid,
        embeddedFont,
    };
}
