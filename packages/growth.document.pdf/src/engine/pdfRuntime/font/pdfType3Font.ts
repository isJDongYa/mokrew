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
import { isMatrix } from '@mokrew/contracts/pdf-values';
import type { PdfMatrix } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNumberArray as numberArray, pdfStreamFromValue as streamFromValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
export function type3FontMatrixForDefinition(fontDict: PdfDictValue | null): PdfMatrix {
    const matrix = numberArray(fontDict?.entries.FontMatrix)?.slice(0,6);
    return isMatrix(matrix)
        ? matrix
        : [0.001, 0, 0, 0.001, 0, 0];
}
export function type3CharProcsForDefinition(objects: Map<string, PdfIndirectObject>, fontDict: PdfDictValue | null): Map<string, { stream: PdfStreamValue; reference?: import("@mokrew/document/pdf/syntax/pdfValues").PdfRefValue }> {
    const charProcs = dictFromValue(dictValue(objects, fontDict, 'CharProcs'));
    const streams = new Map<string, { stream: PdfStreamValue; reference?: import("@mokrew/document/pdf/syntax/pdfValues").PdfRefValue }>();
    if (!charProcs) {
        return streams;
    }
    for (const glyphName of Object.keys(charProcs.entries)) {
        const stream = streamFromValue(dictValue(objects, charProcs, glyphName));
        if (stream) {
            const raw = charProcs.entries[glyphName];
            streams.set(glyphName, { stream, ...((isPdfRef(raw)) && { reference: raw }) });
        }
    }
    return streams;
}
