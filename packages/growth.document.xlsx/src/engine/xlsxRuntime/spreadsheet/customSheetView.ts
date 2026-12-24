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
import type { XlsxCustomSheetViewModel } from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readDataTypeIcons } from './viewDataIcons.js';
import { viewCell } from './worksheetSelection.js';
import { parseXlsxAutoFilter } from './filter.js';
import { parseXlsxHeaderFooter, parseXlsxPageBreaks, parseXlsxPageMargins, parseXlsxPageSetup, parseXlsxPrintOptions, } from './worksheetPrint.js';
import { parseXlsxWorksheetPane, parseXlsxWorksheetSelection, } from './worksheetModel.js';
export function parseXlsxCustomSheetViews(entries: OoxmlArchiveEntries, container: OoxmlXmlElement | undefined, context: Readonly<{ chartSheet?: boolean;
    namespaceUri: string;
    stableSheetId: string;
    worksheetPart: string;
    relationshipAttributeNamespace: string;
    documentRelationshipNamespace: string;
    workbookViewGuids: ReadonlySet<string>;
  }>): readonly XlsxCustomSheetViewModel[] {
    if (!container)
        return Object.freeze([]);
    const views = childOoxmlElements(container);
    if (!context.chartSheet && views.length === 0)
        throw new Error('XLSX customSheetViews must contain at least one customSheetView');
    if (views.some((view) => view.name.namespaceUri !== context.namespaceUri || view.name.localName !== 'customSheetView')) {
        throw new Error('XLSX customSheetViews contains an unsupported child');
    }
    const guids = new Set<string>();
    return Object.freeze(views.map((view, index) => parseCustomSheetView(entries, view, index, context, guids)));
}
function parseCustomSheetView(entries: OoxmlArchiveEntries, element: OoxmlXmlElement, index: number, context: Readonly<{ chartSheet?: boolean;
    namespaceUri: string;
    stableSheetId: string;
    worksheetPart: string;
    relationshipAttributeNamespace: string;
    documentRelationshipNamespace: string;
    workbookViewGuids: ReadonlySet<string>;
  }>, seenGuids: Set<string>): XlsxCustomSheetViewModel {
    const guid = getOoxmlAttribute(element, undefined, 'guid');
    if (!guid || !/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/iu.test(guid)) {
        throw new Error(`XLSX custom sheet view GUID is invalid: ${guid ?? '<missing>'}`);
    }
    const normalizedGuid = guid.toUpperCase();
    if (seenGuids.has(normalizedGuid))
        throw new Error(`Duplicate XLSX custom sheet view GUID: ${guid}`);
    if (!context.workbookViewGuids.has(normalizedGuid)) {
        throw new Error(`XLSX custom sheet view GUID has no corresponding custom workbook view: ${guid}`);
    }
    seenGuids.add(normalizedGuid);
    const children = new Map<string, OoxmlXmlElement>();
    // §18.3.1.24 and §18.3.1.25 share an element name, but the chart
    // variant has neither grid state nor the worksheet page setup type.
    const order = context.chartSheet
        ? ['pageMargins', 'pageSetup', 'headerFooter']
        : ['pane', 'selection', 'rowBreaks', 'colBreaks', 'pageMargins', 'printOptions', 'pageSetup', 'headerFooter', 'autoFilter', 'extLst'];
    let previous = -1;
    for (const child of childOoxmlElements(element)) {
        if (child.name.namespaceUri !== context.namespaceUri)
            throw new Error('XLSX customSheetView contains an unsupported namespace child');
        const position = order.indexOf(child.name.localName);
        if (position < 0)
            throw new Error(`XLSX customSheetView contains an unsupported child: ${child.name.localName}`);
        if (position < previous)
            throw new Error(`XLSX customSheetView child order is invalid: ${child.name.localName}`);
        if (children.has(child.name.localName))
            throw new Error(`Duplicate XLSX customSheetView child: ${child.name.localName}`);
        previous = position;
        children.set(child.name.localName, child);
    }
    const scale = unsigned(element, 'scale', 100);
    if (scale < 10 || scale > 400)
        throw new Error(`XLSX custom sheet view scale must be 10 through 400: ${scale}`);
    const state = enumValue(element, 'state', ['visible', 'hidden', 'veryHidden'], 'visible');
    const pageMargins = parseXlsxPageMargins(children.get('pageMargins'));
    const pageSetup = parseXlsxPageSetup(entries, children.get('pageSetup'), {
        worksheetPart: context.worksheetPart,
        relationshipAttributeNamespace: context.relationshipAttributeNamespace,
        documentRelationshipNamespace: context.documentRelationshipNamespace,
        ...optionalField('chartSheet', context.chartSheet),
    });
    const headerFooter = parseXlsxHeaderFooter(children.get('headerFooter'), context.namespaceUri);
    if (context.chartSheet) return Object.freeze({
        id: `${context.stableSheetId}:custom-view:${encodeURIComponent(normalizedGuid)}`,
        index, guid, scale, state, zoomToFit: bool(element, 'zoomToFit', false),
        ...(pageMargins && { pageMargins }), ...(pageSetup && { pageSetup }), ...(headerFooter && { headerFooter }),
    });
    const paneElement = children.get('pane');
    const selectionElement = children.get('selection');
    if (paneElement && childOoxmlElements(paneElement).length)
        throw new Error('XLSX customSheetView pane must be empty');
    if (selectionElement && childOoxmlElements(selectionElement).length)
        throw new Error('XLSX customSheetView selection must be empty');
    const colorId = unsigned(element, 'colorId', 64);
    const topLeftRaw = getOoxmlAttribute(element, undefined, 'topLeftCell');
    const topLeftCell = topLeftRaw ? formatCell(topLeftRaw) : undefined;
    const viewKind = enumValue(element, 'view', ['normal', 'pageBreakPreview', 'pageLayout'], 'normal');
    const rowBreaks = parseXlsxPageBreaks(children.get('rowBreaks'), context.namespaceUri, `${context.stableSheetId}:custom-view:${index}`, 'row');
    const columnBreaks = parseXlsxPageBreaks(children.get('colBreaks'), context.namespaceUri, `${context.stableSheetId}:custom-view:${index}`, 'column');
    const printOptions = parseXlsxPrintOptions(children.get('printOptions'));
    const autoFilter = parseXlsxAutoFilter(children.get('autoFilter'), context.namespaceUri, `${context.stableSheetId}:custom-view:${index}:auto-filter`);
    return Object.freeze({
        id: `${context.stableSheetId}:custom-view:${encodeURIComponent(normalizedGuid)}`,
        index, guid, scale, colorId,
        showDataTypeIcons: readDataTypeIcons(element),
        showPageBreaks: bool(element, 'showPageBreaks', false),
        showFormulas: bool(element, 'showFormulas', false),
        showGridLines: bool(element, 'showGridLines', true),
        showRowColumnHeaders: bool(element, 'showRowCol', true),
        showOutlineSymbols: bool(element, 'outlineSymbols', true),
        showZeros: bool(element, 'zeroValues', true),
        fitToPage: bool(element, 'fitToPage', false),
        printArea: bool(element, 'printArea', false),
        filter: bool(element, 'filter', false),
        showAutoFilter: bool(element, 'showAutoFilter', false),
        hiddenRows: bool(element, 'hiddenRows', false),
        hiddenColumns: bool(element, 'hiddenColumns', false),
        state,
        filterUnique: bool(element, 'filterUnique', false),
        view: viewKind,
        showRuler: bool(element, 'showRuler', true),
        ...(topLeftCell ? { topLeftCell } : {}),
        ...(paneElement ? { pane: parseXlsxWorksheetPane(paneElement) } : {}),
        ...(selectionElement ? { selection: parseXlsxWorksheetSelection(selectionElement) } : {}),
        ...(rowBreaks ? { rowBreaks } : {}), ...(columnBreaks ? { columnBreaks } : {}),
        ...(pageMargins ? { pageMargins } : {}), ...(printOptions ? { printOptions } : {}),
        ...(pageSetup ? { pageSetup } : {}), ...(headerFooter ? { headerFooter } : {}),
        ...(autoFilter ? { autoFilter } : {}),
    });
}
function bool(element: OoxmlXmlElement, name: string, fallback: boolean): boolean {
    const value = getOoxmlAttribute(element, undefined, name);
    if (value === undefined)
        return fallback;
    if (value === '1' || value === 'true')
        return true;
    if (value === '0' || value === 'false')
        return false;
    throw new Error(`XLSX custom sheet view ${name} boolean is invalid: ${value}`);
}
function unsigned(element: OoxmlXmlElement, name: string, fallback: number): number {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return fallback;
    if (!/^\d+$/u.test(raw))
        throw new Error(`XLSX custom sheet view ${name} is invalid: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX custom sheet view ${name} is out of range: ${raw}`);
    return value;
}
function enumValue<const T extends readonly string[]>(element: OoxmlXmlElement, name: string, values: T, fallback: T[number]): T[number] {
    const value = getOoxmlAttribute(element, undefined, name) ?? fallback;
    if (!values.includes(value))
        throw new Error(`XLSX custom sheet view ${name} is invalid: ${value}`);
    return value;
}
function formatCell(value: string): string {
    return viewCell(value);
}
