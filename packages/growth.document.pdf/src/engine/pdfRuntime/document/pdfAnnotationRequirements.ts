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
import { readPdfAnnotationPath } from './pdfAnnotationPath.js';
import { effectivePdfVersion } from '@mokrew/document/pdf/document/pdfVersion';
import { isPdfDict, isPdfName, type PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';

type Model = Pick<import('./pdfDocumentModel.js').PdfDocumentModel, 'resolve'|'catalog'|'header'>;
type Entries = Record<string,PdfValue>;
export type AnnotationCondition = 'AP' | 'AS' | 'IRT' | 'Vertices';

// An appearance stream has its own dictionary. Only a separate dictionary
// of named streams represents user-selectable appearance states.
export function annotationEntryRequired(model: Model, entries: Entries, key: AnnotationCondition,
                                      version = Number(effectivePdfVersion(model))) {
    const type = model.resolve(entries.Subtype);
    const subtype = isPdfName(type) ? type.value : '';
    if (key === 'Vertices') {
        return (subtype==='Polygon' || subtype==='PolyLine') &&
            (version<2 || !readPdfAnnotationPath(entries.Path,value=>model.resolve(value)));
    }
    if (key === 'AS') {
        const appearance = model.resolve(entries.AP);
        if (!isPdfDict(appearance)) return false;
        return ['N','R','D'].some(variant => {
            const states = model.resolve(appearance.entries[variant]);
            return isPdfDict(states) && Object.values(states.entries).some(raw => model.resolve(raw) != null);
        });
    }
    if (key === 'IRT') {
        if (subtype === 'Text' && version === 1.5) return model.resolve(entries.State) != null;
        return (version >= 1.6 || subtype === 'Projection') && model.resolve(entries.RT) != null;
    }
    if (version < 2 || ['Link','Projection','Popup'].includes(subtype)) return false;
    const box = model.resolve(entries.Rect);
    if (!Array.isArray(box) || box.length !== 4) return false;
    const rect = box.map(element => model.resolve(element));
    return rect.every(Number.isFinite) && (rect[2] !== rect[0] || rect[3] !== rect[1]);
}

export function missingAnnotationEntries(model: Model, entries: Entries) {
    const version = Number(effectivePdfVersion(model));
    const keys: AnnotationCondition[] = ['AP','AS','IRT','Vertices'];
    return keys.filter(key => model.resolve(entries[key]) == null && annotationEntryRequired(model, entries, key, version));
}
