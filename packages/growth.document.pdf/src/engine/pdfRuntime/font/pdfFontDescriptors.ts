// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfFontDescriptors.mjs
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfStreamFromValue as streamFromValue, resolvePdfValue as resolveValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
export function descendantFontValue(objects, fontDict) {
    const descendants = dictValue(objects, fontDict, 'DescendantFonts');
    return Array.isArray(descendants) ? descendants[0] : undefined;
}
export function descendantFontForFont(objects, fontDict) {
    return dictFromValue(resolveValue(objects, descendantFontValue(objects, fontDict)));
}
export function pdfFontDescriptorForFont(objects, fontDict) {
    if (!fontDict) {
        return null;
    }
    const descendant = descendantFontForFont(objects, fontDict);
    return dictFromValue(dictValue(objects, descendant ?? fontDict, 'FontDescriptor'));
}
export function pdfFontFileStreamForDescriptor(objects, descriptor) {
    if (!descriptor) {
        return null;
    }
    const trueType = streamFromValue(dictValue(objects, descriptor, 'FontFile2'));
    if (trueType) {
        return { stream: trueType, mimeType: 'font/ttf', format: 'truetype', sourceKind: 'FontFile2' };
    }
    const type1 = streamFromValue(dictValue(objects, descriptor, 'FontFile'));
    if (type1) {
        return { stream: type1, mimeType: 'application/x-font-type1', format: 'type1', sourceKind: 'FontFile' };
    }
    const fontFile3 = streamFromValue(dictValue(objects, descriptor, 'FontFile3'));
    if (!fontFile3) {
        return null;
    }
    const subtype = nameValue(fontFile3.dict.entries.Subtype);
    if (subtype === 'OpenType') {
        return { stream: fontFile3, mimeType: 'font/otf', format: 'opentype', sourceKind: 'FontFile3' };
    }
    if (subtype === 'Type1C' || subtype === 'CIDFontType0C' || !subtype) {
        return { stream: fontFile3, mimeType: 'font/otf', format: 'opentype', sourceKind: 'FontFile3' };
    }
    return null;
}
