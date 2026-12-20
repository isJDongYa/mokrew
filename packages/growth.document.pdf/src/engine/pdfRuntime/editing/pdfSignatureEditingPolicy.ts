// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/editing/pdfSignatureEditingPolicy.mjs
import { pdfNameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { formerPdfSignatureObjects } from '../document/pdfSignatureCoverage.js';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';

export function countPdfSignatures(model) {
    const { objects } = model;
    let count = 0;
    for (const object of objects.values()) {
        if (!isPdfDict(object.value)) continue;
        const entries = object.value.entries;
        const type = pdfNameValue(resolvePdfValue(objects, entries.Type));
        const fieldType = pdfNameValue(resolvePdfValue(objects, entries.FT));
        if (type === 'Sig' || type === 'DocTimeStamp' || Object.hasOwn(entries, 'ByteRange')
            || fieldType === 'Sig' && entries.V != null && resolvePdfValue(objects, entries.V) !== null) {
            count += 1;
        }
    }
    return count || formerPdfSignatureObjects(model).length;
}
