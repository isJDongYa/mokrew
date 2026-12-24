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
import { pdfNameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { formerPdfSignatureObjects } from '../document/pdfSignatureCoverage.js';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';

type Model = ReturnType<typeof import('../document/pdfDocumentModel.js').parsePdfDocumentModel>;
export function countPdfSignatures(model: Model) {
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
