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
import type { PdfHalftoneSnapshot } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDictFromValue, pdfNameValue, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
function halftoneDict(objects: Map<string, PdfIndirectObject>, value: PdfValue): PdfDictValue | null {
    const resolved = resolvePdfValue(objects, value);
    return pdfStreamFromValue(resolved)?.dict ?? pdfDictFromValue(resolved);
}
export function resolvePdfHalftone(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfHalftoneSnapshot | null | undefined {
    if (typeof value === 'undefined') {
        return undefined;
    }
    if (pdfNameValue(value) === 'Default') {
        return { kind: 'default' };
    }
    const dict = halftoneDict(objects, value);
    if (!dict) {
        return null;
    }
    const halftoneType = pdfNumericValue(dict.entries.HalftoneType);
    if (halftoneType === 1) {
        const frequency = pdfNumericValue(dict.entries.Frequency);
        const angle = pdfNumericValue(dict.entries.Angle);
        const spotFunction = pdfNameValue(dict.entries.SpotFunction);
        return {
            kind: 'screen',
            halftoneType: 1,
            ...(typeof frequency === 'number' ? { frequency } : {}),
            ...(typeof angle === 'number' ? { angle } : {}),
            ...(spotFunction ? { spotFunction } : {}),
        };
    }
    return {
        kind: 'dictionary',
        ...(typeof halftoneType === 'number' ? { halftoneType } : {}),
        keys: Object.keys(dict.entries).sort(),
    };
}
