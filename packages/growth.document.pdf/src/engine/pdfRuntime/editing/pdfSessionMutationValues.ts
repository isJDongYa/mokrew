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
import type { PdfRefValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { normalPdfAnnotationAppearanceValue } from '../document/pdfAnnotationAppearanceResolver.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export function resolvePdfArray(model: PdfDocumentModel, value: PdfValue | undefined): PdfValue[] {
    if (value === undefined) return [];
    const resolved = model.resolve(value);
    return Array.isArray(resolved) ? [...resolved] : [];
}

export function appendPdfPageContent(model: PdfDocumentModel, contents: PdfValue | undefined, streamRef: PdfRefValue) {
    if (contents === undefined || contents === null) return streamRef;
    const resolved = model.resolve(contents);
    return Array.isArray(resolved) ? [...resolved, streamRef] : [contents, streamRef];
}

export function resolvedPdfDict(model: PdfDocumentModel, value: unknown) {
    const resolved = model.resolve(value);
    return isPdfDict(resolved) ? resolved : null;
}

export function samePdfRef(left: PdfValue | undefined, right: PdfValue | undefined) {
    return isPdfRef(left) && isPdfRef(right)
        && left.objectNumber === right.objectNumber
        && left.generationNumber === right.generationNumber;
}

// An annotation may share its appearance and state dictionaries with other
// objects. Replace only the edited normal appearance, never the shared input.
export function setPdfNormalAppearance(model: PdfDocumentModel, entries: Record<string, PdfValue>, reference: PdfRefValue) {
    const appearance = resolvedPdfDict(model, entries.AP)?.entries ?? {};
    const states = resolvedPdfDict(model, appearance.N)?.entries;
    let normal: PdfValue = reference;
    if (states) {
        let state = pdfNameValue(model.resolve(entries.AS));
        if (!state) {
            const selected = normalPdfAnnotationAppearanceValue(model.objects, pdfDict(entries));
            state = selected ? Object.keys(states).find(key => states[key] === selected) ?? null : null;
            if (!state) {
                state = 'Default';
                for (let n = 1; Object.hasOwn(states, state); n++) state = 'Default' + n;
            }
            entries.AS = pdfName(state);
        }
        normal = pdfDict({ ...states, [state]: reference });
    } else if (!resolvedPdfDict(model, appearance.R) && !resolvedPdfDict(model, appearance.D)) {
        delete entries.AS;
    }
    entries.AP = pdfDict({ ...appearance, N: normal });
}
