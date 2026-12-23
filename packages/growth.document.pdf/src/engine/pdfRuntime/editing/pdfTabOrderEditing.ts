import type { PdfOperation } from '../pdfTypes.js';
import type { PdfPageModel, PdfRefValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfAnnotationTabModes } from '../document/pdfAnnotationTabOrder.js';
import { pdfStructureRefKey } from '../document/pdfDocumentStructureHelpers.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfArray, resolvedPdfDict } from './pdfSessionMutationValues.js';
import { pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

function widgetsOnPage(model: PdfDocumentModel, values: any[]) {
    return values.filter(value => pdfNameValue(resolvedPdfDict(model, value)?.entries.Subtype) === 'Widget');
}

const widgetId = (value: PdfRefValue) => isPdfRef(value) ? 'annot:' + pdfStructureRefKey(value) : undefined;

export function validatePdfTabOrder(model: PdfDocumentModel, page: PdfPageModel, command: PdfOperation) {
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

export function writePdfTabOrder(model: PdfDocumentModel, entries: Record<string, any>, command: PdfOperation) {
    if (command.mode === null) delete entries.Tabs;
    else entries.Tabs = pdfName(command.mode);
    if (!command.widgetIds) return;
    const annotations = resolvePdfArray(model, entries.Annots);
    const widgets = new Map(widgetsOnPage(model, annotations).map(value => [widgetId(value), value]));
    const ordered = command.widgetIds.filter((id: string) => widgets.has(id)).map((id: string) => widgets.get(id));
    if (ordered.length !== widgets.size) throw new Error('PDF widget order no longer matches the page');
    let index = 0;
    entries.Annots = annotations.map(value => widgets.has(widgetId(value)) ? ordered[index++] : value);
}
