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
import type { PdfFontFileStream } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNameValue as nameValue, pdfStreamFromValue as streamFromValue, resolvePdfValue as resolveValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
export function descendantFontValue(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue | null): PdfValue | undefined {
    const descendants = dictValue(objects, fontDict, 'DescendantFonts');
    return Array.isArray(descendants) ? descendants[0] : undefined;
}
export function descendantFontForFont(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue | null): PdfDictValue | null {
    return dictFromValue(resolveValue(objects, descendantFontValue(objects, fontDict)));
}
export function pdfFontDescriptorForFont(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue | null): PdfDictValue | null {
    if (!fontDict) {
        return null;
    }
    const descendant = descendantFontForFont(objects, fontDict);
    return dictFromValue(dictValue(objects, descendant ?? fontDict, 'FontDescriptor'));
}
export function pdfFontFileStreamForDescriptor(objects: Map<string, PdfIndirectObject>, descriptor: PdfDictValue | null, fontDict?: PdfDictValue | null): PdfFontFileStream | null {
    if (!descriptor) {
        return null;
    }
    const trueType = streamFromValue(dictValue(objects, descriptor, 'FontFile2'));
    if (trueType) {
        return { stream: trueType, mimeType: 'font/ttf', format: 'truetype', sourceKind: 'FontFile2' };
    }
    // /FontFile belongs to a Type 1 or multiple-master font only. In
    // particular it cannot take precedence over a CID program in /FontFile3.
    const owner=fontDict && (descendantFontForFont(objects,fontDict) ?? fontDict);
    const subtypeName=owner && nameValue(dictValue(objects,owner,'Subtype'));
    const type1 = (!subtypeName || ['MMType1','Type1'].includes(subtypeName)) &&
        streamFromValue(dictValue(objects, descriptor, 'FontFile'));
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
