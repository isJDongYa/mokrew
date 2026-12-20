// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfType3Font.mjs
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNumberArray as numberArray, pdfStreamFromValue as streamFromValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
export function type3FontMatrixForDefinition(fontDict) {
    const matrix = numberArray(fontDict?.entries.FontMatrix);
    return matrix && matrix.length >= 6
        ? matrix.slice(0, 6)
        : [0.001, 0, 0, 0.001, 0, 0];
}
export function type3CharProcsForDefinition(objects, fontDict) {
    const charProcs = dictFromValue(dictValue(objects, fontDict, 'CharProcs'));
    const streams = new Map();
    if (!charProcs) {
        return streams;
    }
    for (const glyphName of Object.keys(charProcs.entries)) {
        const stream = streamFromValue(dictValue(objects, charProcs, glyphName));
        if (stream) {
            const raw = charProcs.entries[glyphName];
            streams.set(glyphName, { stream, reference: isPdfRef(raw) ? raw : undefined });
        }
    }
    return streams;
}
