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
import type { PdfPatternContext, PdfPatternDict, PdfTilingPatternMetadata } from '../pdfTypes.js';
import { pdfDictFromValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, pdfStreamFromValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
function resolvePatternValue(context: PdfPatternContext, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined): unknown {
    return context.resolveValue(value);
}
function dictValue(context: PdfPatternContext, dict: PdfPatternDict, key: string): unknown {
    return resolvePatternValue(context, dict.entries[key]);
}
function integerInRange<const TValues extends readonly number[]>(value: unknown, allowedValues: TValues, fallback: TValues[number]): TValues[number] {
    const numberValue = numericValue(value);
    return numberValue!==null && allowedValues.includes(numberValue) ? numberValue : fallback;
}
function normalizedPdfBox(value: unknown): [number, number, number, number] | null {
    const values = numberArray(value);
    if (!values || values.length < 4) {
        return null;
    }
    const [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = values;
    if (x1 === x2 || y1 === y2) {
        return null;
    }
    return [x1, y1, x2, y2];
}
function normalizedPdfMatrix(value: unknown): [number, number, number, number, number, number] {
    const values = numberArray(value)?.slice(0,6);
    return isMatrix(values)
        ? values
        : [1, 0, 0, 1, 0, 0];
}
export function resolvePdfTilingPattern(context: PdfPatternContext, value: import('@mokrew/document/pdf/syntax/pdfValues').PdfValue | undefined): PdfTilingPatternMetadata | null {
    const stream = pdfStreamFromValue(resolvePatternValue(context, value));
    if (!stream) {
        return null;
    }
    const patternType = numericValue(dictValue(context, stream.dict, 'PatternType'));
    if (patternType !== 1) {
        return null;
    }
    const bbox = normalizedPdfBox(dictValue(context, stream.dict, 'BBox'));
    const xStep = numericValue(dictValue(context, stream.dict, 'XStep'));
    const yStep = numericValue(dictValue(context, stream.dict, 'YStep'));
    if (!bbox || xStep === null || yStep === null || xStep === 0 || yStep === 0) {
        return null;
    }
    const resources = resolvePatternValue(context, stream.dict.entries.Resources);
    return {
        patternType: 1,
        paintType: integerInRange(dictValue(context, stream.dict, 'PaintType'), [1, 2], 1),
        tilingType: integerInRange(dictValue(context, stream.dict, 'TilingType'), [1, 2, 3], 1),
        bbox,
        xStep,
        yStep,
        matrix: normalizedPdfMatrix(dictValue(context, stream.dict, 'Matrix')),
        resources: pdfDictFromValue(resources),
        stream,
    };
}
