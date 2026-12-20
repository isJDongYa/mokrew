// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/graphics/pdfShadingDiagnostics.mjs
import { pdfDictFromValue, pdfDictValue, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfTilingPattern } from './pdfPatterns.js';
import { resolvePdfShading, resolvePdfShadingPattern, } from './pdfShadings.js';
function resourceObjectNumber(value) {
    return isPdfRef(value) ? value.objectNumber : undefined;
}
function unsupportedResource(kind, name, value) {
    return {
        kind,
        name,
        objectNumber: resourceObjectNumber(value),
    };
}
function unsupportedPdfPatternResources(objects, patterns, resources) {
    if (!patterns) {
        return [];
    }
    const context = {
        resolveValue(entry) {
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
function unsupportedPdfShadingResources(objects, shadings, resources) {
    if (!shadings) {
        return [];
    }
    return Object.entries(shadings.entries).flatMap(([name, value]) => (resolvePdfShading(objects, value, resources) ? [] : [unsupportedResource('Shading', name, value)]));
}
export function unsupportedPdfPatternOrShadingResources(objects, resources) {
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
