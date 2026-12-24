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
import type { PdfPageModel, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfAnnotationTabModes } from '../document/pdfAnnotationTabOrder.js';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfArray, resolvedPdfDict } from './pdfSessionMutationValues.js';
import { pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

export interface TabOrder {
    pageNumber: number;
    mode: 'A'|'R'|'C'|'S'|'W'|null;
    widgetIds?: string[];
}

function widgetsOnPage(model: PdfDocumentModel, values: readonly PdfValue[]) {
    return values.filter(value => pdfNameValue(resolvedPdfDict(model, value)?.entries.Subtype) === 'Widget');
}

const widgetId = (value: PdfValue) => isPdfRef(value) ? 'annot:' + pdfStructureRefKey(value) : undefined;

export function validatePdfTabOrder(model: PdfDocumentModel, page: PdfPageModel, command: TabOrder) {
    if (command.mode !== null && !pdfAnnotationTabModes.has(command.mode)) throw new RangeError('Invalid PDF annotation tab order');
    if (command.widgetIds === undefined) return;
    if (command.mode !== 'W' || !Array.isArray(command.widgetIds) || !command.widgetIds.length) {
        throw new TypeError('Manual PDF widget order requires /Tabs /W and all widget identities');
    }
    const expected = widgetsOnPage(model, resolvePdfArray(model, page.dict.entries.Annots)).map(widgetId);
    if (expected.includes(undefined) || expected.length !== command.widgetIds.length
        || new Set(command.widgetIds).size !== expected.length || !command.widgetIds.every(id => expected.includes(id))) {
        throw new RangeError('PDF widget order must contain each widget on the selected page exactly once');
    }
}

export function writePdfTabOrder(model: PdfDocumentModel, entries: Record<string, PdfValue>, command: TabOrder) {
    if (command.mode === null) delete entries.Tabs;
    else entries.Tabs = pdfName(command.mode);
    if (!command.widgetIds) return;
    const annotations = resolvePdfArray(model, entries.Annots);
    const widgets = new Map(widgetsOnPage(model, annotations).map(value => [widgetId(value), value]));
    const ids: string[]=command.widgetIds;
    const ordered=ids.flatMap(id=>{
        const widget=widgets.get(id);
        return widget===undefined ? [] : [widget];
    });
    if (ordered.length !== widgets.size) throw new Error('PDF widget order no longer matches the page');
    let index = 0;
    entries.Annots = annotations.map(value => {
        const id=widgetId(value);
        if (!id || !widgets.has(id)) return value;
        const replacement=ordered[index++];
        if (!replacement) throw new Error('PDF widget order no longer matches the page');
        return replacement;
    });
}
