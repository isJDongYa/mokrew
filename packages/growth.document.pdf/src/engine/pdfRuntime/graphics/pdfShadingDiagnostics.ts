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
import type { PdfUnsupportedPatternOrShadingResource } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDictFromValue, pdfDictValue, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfTilingPattern } from './pdfPatterns.js';
import { resolvePdfShading, resolvePdfShadingPattern, } from './pdfShadings.js';
function resourceObjectNumber(value: PdfValue): PdfRefValue['objectNumber'] | undefined {
    return isPdfRef(value) ? value.objectNumber : undefined;
}
function unsupportedResource(kind: 'Pattern' | 'Shading', name: string, value: PdfValue): PdfUnsupportedPatternOrShadingResource {
    return {
        kind,
        name,
        ...optionalField('objectNumber', resourceObjectNumber(value)),
    };
}
function unsupportedPdfPatternResources(objects: Map<string, PdfIndirectObject>, patterns: PdfDictValue | null, resources: PdfDictValue | null): PdfUnsupportedPatternOrShadingResource[] {
    if (!patterns) {
        return [];
    }
    const context = {
        resolveValue(entry: PdfValue | undefined) {
            return typeof entry === 'undefined' ? undefined : resolvePdfValue(objects, entry);
        },
    };
    return Object.entries(patterns.entries).flatMap(([name, value]) => {
        const resolved = resolvePdfValue(objects, value);
        const dict = pdfStreamFromValue(resolved)?.dict ?? pdfDictFromValue(resolved);
        if (!dict) {
            return [unsupportedResource('Pattern', name, value)];
        }
        const patternType = pdfNumericValue(pdfDictValue(objects, dict, 'PatternType'));
        const supported = patternType === 1
            ? Boolean(resolvePdfTilingPattern(context, value))
            : patternType === 2 && Boolean(resolvePdfShadingPattern(objects, value, resources));
        return supported ? [] : [unsupportedResource('Pattern', name, value)];
    });
}
function unsupportedPdfShadingResources(objects: Map<string, PdfIndirectObject>, shadings: PdfDictValue | null, resources: PdfDictValue | null): PdfUnsupportedPatternOrShadingResource[] {
    if (!shadings) {
        return [];
    }
    return Object.entries(shadings.entries).flatMap(([name, value]) => (resolvePdfShading(objects, value, resources) ? [] : [unsupportedResource('Shading', name, value)]));
}
export function unsupportedPdfPatternOrShadingResources(objects: Map<string, PdfIndirectObject>, resources: PdfDictValue | null): PdfUnsupportedPatternOrShadingResource[] {
    if (!resources) {
        return [];
    }
    const patterns = pdfDictFromValue(pdfDictValue(objects, resources, 'Pattern'));
    const shadings = pdfDictFromValue(pdfDictValue(objects, resources, 'Shading'));
    return [
        ...unsupportedPdfPatternResources(objects, patterns, resources),
        ...unsupportedPdfShadingResources(objects, shadings, resources),
    ];
}
