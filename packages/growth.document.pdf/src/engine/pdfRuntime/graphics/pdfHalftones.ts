// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/graphics/pdfHalftones.mjs
import { pdfDictFromValue, pdfNameValue, pdfNumericValue, pdfStreamFromValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
function halftoneDict(objects, value) {
    const resolved = resolvePdfValue(objects, value);
    return pdfStreamFromValue(resolved)?.dict ?? pdfDictFromValue(resolved);
}
export function resolvePdfHalftone(objects, value) {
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
