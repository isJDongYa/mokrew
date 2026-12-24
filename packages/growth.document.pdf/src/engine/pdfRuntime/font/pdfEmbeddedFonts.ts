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
import type { PdfCffFont, PdfEmbeddedFontResource, PdfTrueTypeFont } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfFontFamilyFromResourceId, pdfFontResourceId, } from '../document/pdfResourceIds.js';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { pdfDictValue as dictValue, pdfNameValue as nameValue, pdfNumericValue, pdfStreamFromValue as streamFromValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfName, } from '@mokrew/document/pdf/syntax/pdfValues';
import { parsePdfCffFont } from './pdfCff.js';
import { pdfFontDescriptorForFont, pdfFontFileStreamForDescriptor, } from './pdfFontDescriptors.js';
import { parsePdfTrueTypeFont } from './pdfTruetype.js';
import { parsePdfType1 } from './pdfType1.js';
import { pdfSfntTableSlice, readPdfSfntTables } from './pdfTruetypeReader.js';
export function embeddedFontForDefinition(objects: Map<string, PdfIndirectObject>, resourceName: string, fontDict: PdfDictValue | null, fontRef: PdfRefValue | null, displayName: string): PdfEmbeddedFontResource | null {
    const resourceId = pdfFontResourceId(resourceName, fontRef);
    if (!resourceId) {
        return null;
    }
    const descriptor = pdfFontDescriptorForFont(objects, fontDict);
    const fontFile = pdfFontFileStreamForDescriptor(objects, descriptor, fontDict);
    if (!fontFile || fontFile.sourceKind === 'FontFile') {
        return null;
    }
    return {
        resourceId,
        displayName,
        fontFamily: pdfFontFamilyFromResourceId(resourceId),
        mimeType: fontFile.mimeType,
        format: fontFile.format,
    };
}
export function trueTypeFontForDefinition(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue | null): PdfTrueTypeFont | null {
    const descriptor = pdfFontDescriptorForFont(objects, fontDict);
    const fontFile = pdfFontFileStreamForDescriptor(objects, descriptor, fontDict);
    if (!fontFile || fontFile.sourceKind !== 'FontFile2' && nameValue(fontFile.stream.dict.entries.Subtype)!=='OpenType') {
        return null;
    }
    return parsePdfTrueTypeFont(decodePdfEmbeddedStreamData(objects,fontFile.stream));
}
export function type1FontForDefinition(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue | null) {
    const descriptor = pdfFontDescriptorForFont(objects,fontDict);
    const fontFile = pdfFontFileStreamForDescriptor(objects,descriptor,fontDict);
    if (fontFile?.sourceKind !== 'FontFile') return null;
    const stream = fontFile.stream;
    try {
        return parsePdfType1(decodePdfEmbeddedStreamData(objects,stream),
            pdfNumericValue(dictValue(objects,stream.dict,'Length1')) ?? undefined,
            pdfNumericValue(dictValue(objects,stream.dict,'Length2')) ?? undefined);
    } catch {
        return null;
    }
}
export function cffFontForDefinition(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue | null): PdfCffFont | null {
    const descriptor = pdfFontDescriptorForFont(objects, fontDict);
    const fontFile = pdfFontFileStreamForDescriptor(objects, descriptor, fontDict);
    if (!fontFile || fontFile.sourceKind !== 'FontFile3') {
        return null;
    }
    const subtype = nameValue(fontFile.stream.dict.entries.Subtype);
    if (subtype === 'OpenType') {
        const sfnt=decodePdfEmbeddedStreamData(objects,fontFile.stream);
        const tables=readPdfSfntTables(sfnt,0);
        const cff=tables && pdfSfntTableSlice(sfnt,tables,'CFF ');
        return cff ? parsePdfCffFont(cff) : null;
    }
    if (subtype !== 'Type1C' && subtype !== 'CIDFontType0C' && subtype !== undefined && subtype !== null) {
        return null;
    }
    return parsePdfCffFont(decodePdfEmbeddedStreamData(objects,fontFile.stream));
}
export function cidToGidMapForDefinition(objects: Map<string, PdfIndirectObject>, descendant: PdfDictValue | null): Map<number, number> | 'identity' | null {
    const value = dictValue(objects, descendant, 'CIDToGIDMap');
    if (isPdfName(value) && value.value === 'Identity') {
        return 'identity';
    }
    const stream = streamFromValue(value);
    if (!stream) {
        return value===undefined ? 'identity' : null;
    }
    const decoded = decodePdfEmbeddedStreamData(objects,stream);
    const map = new Map<number, number>();
    for (let offset = 0; offset + 1 < decoded.length; offset += 2) {
        map.set(offset / 2, decoded.readUInt16BE(offset));
    }
    return map;
}
