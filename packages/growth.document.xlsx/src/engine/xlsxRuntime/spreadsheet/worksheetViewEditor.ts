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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { isList } from './array.js';
import type {
  XlsxWorksheetPaneEdit, XlsxWorksheetPanePosition, XlsxWorksheetPaneState, XlsxWorksheetPropertiesEdit,
  XlsxWorksheetSelectionEdit, XlsxWorksheetViewKind, XlsxWorksheetViewStateEdit,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { viewCell, worksheetSelection } from './worksheetSelection.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel, } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { setDataTypeIcons } from './viewDataIcons.js';
export function applyXlsxWorksheetPropertiesEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetPropertiesEdit): readonly string[] {
    validatePropertiesEdit(edit);
    const target = worksheetEditTarget(entries, edit.sheetId);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const { document, root } = worksheetDocument(entries, target.partPath, target.namespaceUri);
    const hasMutation = edit.summaryBelow !== undefined || edit.autoPageBreaks !== undefined || edit.fitToPage !== undefined || PROPERTY_ATTRIBUTE_NAMES.some(([field]) => edit[field] !== undefined);
    if (!hasMutation)
        return Object.freeze([]);
    const properties = ensureWorksheetChild(root, target.namespaceUri, 'sheetPr');
    for (const [field, attribute, kind] of PROPERTY_ATTRIBUTE_NAMES) {
        const value = edit[field];
        if (value === undefined)
            continue;
        if (kind === 'boolean' && (typeof value==='boolean' || value===null))
            setBooleanAttribute(properties, attribute, value);
        else
            setOoxmlAttribute(properties, ooxmlName('', attribute, ''), value === null ? undefined : String(value));
    }
    if (edit.summaryBelow !== undefined) {
        const value = edit.summaryBelow;
        if (value !== null && typeof value !== 'boolean') throw new TypeError('XLSX summaryBelow must be a boolean or null');
        let outline = firstOoxmlElement(properties, target.namespaceUri, 'outlinePr');
        if (!outline && value !== null) {
            outline = ooxmlElement(ooxmlName(properties.name.prefix, 'outlinePr', target.namespaceUri));
            const pageOptions = firstOoxmlElement(properties, target.namespaceUri, 'pageSetUpPr');
            if (pageOptions) properties.children.splice(properties.children.indexOf(pageOptions), 0, outline);
            else properties.children.push(outline);
        }
        if (outline) setBooleanAttribute(outline, 'summaryBelow', value);
    }
    for (const field of ['fitToPage', 'autoPageBreaks'] as const) {
        const value = edit[field];
        if (value === undefined) continue;
        if (value !== null && typeof value !== 'boolean') throw new TypeError('XLSX ' + field + ' must be a boolean or null');
        let pageOptions = firstOoxmlElement(properties, target.namespaceUri, 'pageSetUpPr');
        if (!pageOptions && value !== null) {
            pageOptions = ooxmlElement(ooxmlName(properties.name.prefix, 'pageSetUpPr', target.namespaceUri));
            properties.children.push(pageOptions);
        }
        if (pageOptions) setBooleanAttribute(pageOptions, field, value);
    }
    return Object.freeze(writeXlsxPartTree(entries, target.partPath, document) ? [target.partPath] : []);
}
export function applyXlsxWorksheetTabColorEdit(entries: Map<string, Uint8Array>, { sheetId, rgb }: {sheetId: string; rgb: string | null}) {
    if (rgb !== null && (typeof rgb !== 'string' || !/^[0-9A-Fa-f]{8}$/u.test(rgb))) {
        throw new TypeError('XLSX worksheet tab color requires eight ARGB digits');
    }
    const target = worksheetEditTarget(entries, sheetId);
    const { document, root } = worksheetDocument(entries, target.partPath, target.namespaceUri);
    const current = firstOoxmlElement(root, target.namespaceUri, 'sheetPr');
    if (rgb === null && !current) return [];
    const properties = current ?? ensureWorksheetChild(root, target.namespaceUri, 'sheetPr');
    const old = firstOoxmlElement(properties, target.namespaceUri, 'tabColor');
    if (old) properties.children.splice(properties.children.indexOf(old), 1);
    if (rgb !== null) properties.children.unshift(ooxmlElement(ooxmlName(properties.name.prefix, 'tabColor', target.namespaceUri), [
        { name: ooxmlName('', 'rgb', ''), value: rgb.toUpperCase() },
    ]));
    return Object.freeze(writeXlsxPartTree(entries, target.partPath, document) ? [target.partPath] : []);
}
export function applyXlsxWorksheetViewStateEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetViewStateEdit): readonly string[] {
    validateXlsxWorksheetViewEdit(edit);
    const target = worksheetEditTarget(entries, edit.sheetId);
    const workbook = parseXlsxWorkbookModel(entries);
    if (edit.workbookViewId >= Math.max(1, workbook.views.length)) {
        throw new Error(`XLSX sheetView workbookViewId does not identify a workbook view: ${edit.workbookViewId}`);
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const { document, root } = worksheetDocument(entries, target.partPath, target.namespaceUri);
    const sheetViews = ensureWorksheetChild(root, target.namespaceUri, 'sheetViews');
    const views = childOoxmlElements(sheetViews, target.namespaceUri, 'sheetView');
    const matches = views.filter((view) => Number(getOoxmlAttribute(view, undefined, 'workbookViewId')) === edit.workbookViewId);
    if (matches.length > 1)
        throw new Error(`Duplicate XLSX sheetView workbookViewId: ${edit.workbookViewId}`);
    const view = matches[0] ?? createSheetView(sheetViews, views, target.namespaceUri, edit.workbookViewId);
    for (const [field, attribute] of VIEW_BOOLEAN_ATTRIBUTES) {
        const value = edit[field];
        if (value !== undefined)
            setBooleanAttribute(view, attribute, value);
    }
    setOptionalAttribute(view, 'view', edit.view);
    setOptionalAttribute(view, 'topLeftCell', edit.topLeftCell == null ? edit.topLeftCell : viewCell(edit.topLeftCell));
    setOptionalAttribute(view, 'colorId', edit.colorId);
    setOptionalAttribute(view, 'zoomScale', edit.zoomScale);
    setOptionalAttribute(view, 'zoomScaleNormal', edit.zoomScaleNormal);
    setOptionalAttribute(view, 'zoomScaleSheetLayoutView', edit.zoomScaleSheetLayoutView);
    setOptionalAttribute(view, 'zoomScalePageLayoutView', edit.zoomScalePageLayoutView);
    if (edit.pane !== undefined)
        setPane(view, target.namespaceUri, edit.pane);
    if (edit.selections !== undefined)
        setSelections(view, target.namespaceUri, edit.selections);
    if (edit.showDataTypeIcons !== undefined) {
        setDataTypeIcons(view, edit.showDataTypeIcons);
    }
    return Object.freeze(writeXlsxPartTree(entries, target.partPath, document) ? [target.partPath] : []);
}
const PROPERTY_ATTRIBUTE_NAMES = Object.freeze([
    ['syncHorizontal', 'syncHorizontal', 'boolean'],
    ['syncVertical', 'syncVertical', 'boolean'],
    ['syncReference', 'syncRef', 'value'],
    ['transitionEvaluation', 'transitionEvaluation', 'boolean'],
    ['transitionEntry', 'transitionEntry', 'boolean'],
    ['published', 'published', 'boolean'],
    ['codeName', 'codeName', 'value'],
    ['filterMode', 'filterMode', 'boolean'],
    ['enableFormatConditionsCalculation', 'enableFormatConditionsCalculation', 'boolean'],
] as const);
const VIEW_BOOLEAN_ATTRIBUTES = Object.freeze([
    ['windowProtection', 'windowProtection'],
    ['showFormulas', 'showFormulas'],
    ['showGridLines', 'showGridLines'],
    ['showRowColumnHeaders', 'showRowColHeaders'],
    ['showZeros', 'showZeros'],
    ['rightToLeft', 'rightToLeft'],
    ['tabSelected', 'tabSelected'],
    ['showRuler', 'showRuler'],
    ['showOutlineSymbols', 'showOutlineSymbols'],
    ['defaultGridColor', 'defaultGridColor'],
    ['showWhiteSpace', 'showWhiteSpace'],
] as const);
function validatePropertiesEdit(edit: XlsxWorksheetPropertiesEdit): void {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    for (const [field, , kind] of PROPERTY_ATTRIBUTE_NAMES) {
        const value = edit[field];
        if (kind === 'boolean' && value !== undefined && value !== null && typeof value !== 'boolean') {
            throw new TypeError(`XLSX worksheet ${field} must be a boolean or null`);
        }
    }
    if (edit.codeName !== undefined && edit.codeName !== null && typeof edit.codeName !== 'string') {
        throw new TypeError('XLSX worksheet codeName must be a string or null');
    }
    if (edit.syncReference !== undefined && edit.syncReference !== null) {
        parseXlsxCellRangeReference(edit.syncReference);
    }
}
export function validateXlsxWorksheetViewEdit(edit: XlsxWorksheetViewStateEdit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    validateUnsignedInteger('workbookViewId', edit.workbookViewId);
    for (const [field] of VIEW_BOOLEAN_ATTRIBUTES) {
        const value = edit[field];
        if (value !== undefined && typeof value !== 'boolean') {
            throw new TypeError(`XLSX sheet view ${field} must be a boolean`);
        }
    }
    if (edit.showDataTypeIcons !== undefined && typeof edit.showDataTypeIcons !== 'boolean') {
        throw new TypeError('XLSX sheet view showDataTypeIcons must be a boolean');
    }
    if (edit.view !== undefined && !isViewKind(edit.view))
        throw new TypeError(`XLSX sheet view kind is invalid: ${edit.view}`);
    if (edit.topLeftCell !== undefined && edit.topLeftCell !== null)
        viewCell(edit.topLeftCell);
    validateNullableUnsignedInteger('colorId', edit.colorId);
    for (const [name, value] of Object.entries({
        zoomScale: edit.zoomScale,
        zoomScaleNormal: edit.zoomScaleNormal,
        zoomScaleSheetLayoutView: edit.zoomScaleSheetLayoutView,
        zoomScalePageLayoutView: edit.zoomScalePageLayoutView,
    }))
        validateZoom(name, value);
    if (edit.pane !== undefined && edit.pane !== null)
        validatePane(edit.pane);
    if (edit.selections !== undefined) {
        if (!isList(edit.selections))
            throw new TypeError('XLSX sheet selections must be an array');
        const panes = new Set<string>();
        for (const selection of edit.selections) {
            worksheetSelection(selection);
            const pane = selection.pane ?? 'topLeft';
            if (panes.has(pane))
                throw new TypeError(`Duplicate XLSX selection pane: ${pane}`);
            panes.add(pane);
        }
    }
}
function validatePane(pane: XlsxWorksheetPaneEdit): void {
    for (const [name, value] of Object.entries({ xSplit: pane.xSplit, ySplit: pane.ySplit })) {
        if (value !== undefined && (!Number.isFinite(value) || value < 0)) {
            throw new TypeError(`XLSX pane ${name} must be a finite non-negative number`);
        }
    }
    if (pane.topLeftCell !== undefined)
        viewCell(pane.topLeftCell);
    if (pane.activePane !== undefined && !isPanePosition(pane.activePane)) {
        throw new TypeError(`XLSX pane activePane is invalid: ${pane.activePane}`);
    }
    if (pane.state !== undefined && !isPaneState(pane.state))
        throw new TypeError(`XLSX pane state is invalid: ${pane.state}`);
    const state = pane.state ?? 'split';
    if (state !== 'split') {
        if (pane.xSplit !== undefined && !Number.isSafeInteger(pane.xSplit))
            throw new TypeError('XLSX frozen pane xSplit must be an integer');
        if (pane.ySplit !== undefined && !Number.isSafeInteger(pane.ySplit))
            throw new TypeError('XLSX frozen pane ySplit must be an integer');
    }
}
function worksheetEditTarget(entries: Map<string, Uint8Array>, sheetId: string) {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose worksheet view state: ${sheet.name}`);
    return { partPath: sheet.partPath, namespaceUri: inspection.profile.spreadsheetml };
}
function worksheetDocument(entries: OoxmlArchiveEntries, partPath: string, namespaceUri: string) {
    const document = readXlsxPartTree(entries, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return { document, root };
}
function ensureWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, localName: 'sheetPr' | 'sheetViews'): OoxmlXmlElement {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
        return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const desiredOrder = requireWorksheetChildOrder(localName);
    const insertionIndex = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
    root.children.splice(insertionIndex >= 0 ? insertionIndex : root.children.length, 0, element);
    return element;
}
function createSheetView(sheetViews: OoxmlXmlElement, views: readonly OoxmlXmlElement[], namespaceUri: string, workbookViewId: number): OoxmlXmlElement {
    const view = ooxmlElement(ooxmlName(sheetViews.name.prefix, 'sheetView', namespaceUri), [{ name: ooxmlName('', 'workbookViewId', ''), value: String(workbookViewId) }]);
    const next = views.find((candidate) => Number(getOoxmlAttribute(candidate, undefined, 'workbookViewId')) > workbookViewId);
    const before = next ?? childOoxmlElements(sheetViews, namespaceUri, 'extLst')[0];
    const index = before ? sheetViews.children.indexOf(before) : -1;
    sheetViews.children.splice(index >= 0 ? index : sheetViews.children.length, 0, view);
    return view;
}
function setPane(view: OoxmlXmlElement, namespaceUri: string, edit: XlsxWorksheetPaneEdit | null): void {
    const panes = childOoxmlElements(view, namespaceUri, 'pane');
    if (panes.length > 1)
        throw new Error('XLSX sheetView contains duplicate pane elements');
    if (edit === null) {
        if (panes[0])
            view.children.splice(view.children.indexOf(panes[0]), 1);
        return;
    }
    const pane = panes[0] ?? ooxmlElement(ooxmlName(view.name.prefix, 'pane', namespaceUri));
    if (!panes[0]) {
        const boundary = view.children.findIndex((node) => isViewChild(node, namespaceUri, ['selection', 'pivotSelection', 'extLst']));
        view.children.splice(boundary >= 0 ? boundary : view.children.length, 0, pane);
    }
    setOptionalAttribute(pane, 'xSplit', edit.xSplit);
    setOptionalAttribute(pane, 'ySplit', edit.ySplit);
    setOptionalAttribute(pane, 'topLeftCell', edit.topLeftCell == null ? edit.topLeftCell : viewCell(edit.topLeftCell));
    setOptionalAttribute(pane, 'activePane', edit.activePane);
    setOptionalAttribute(pane, 'state', edit.state);
}
function setSelections(view: OoxmlXmlElement, namespaceUri: string, selections: readonly XlsxWorksheetSelectionEdit[]): void {
    view.children = view.children.filter((node) => !isViewChild(node, namespaceUri, ['selection']));
    const elements = selections.map((selection) => {
        const viewSelection = worksheetSelection(selection);
        return ooxmlElement(ooxmlName(view.name.prefix, 'selection', namespaceUri), [
            { name: ooxmlName('', 'pane', ''), value: viewSelection.pane },
            { name: ooxmlName('', 'activeCell', ''), value: viewSelection.activeCell },
            { name: ooxmlName('', 'activeCellId', ''), value: String(viewSelection.activeCellId) },
            { name: ooxmlName('', 'sqref', ''), value: viewSelection.ranges.join(' ') },
        ]);
    });
    const boundary = view.children.findIndex((node) => isViewChild(node, namespaceUri, ['pivotSelection', 'extLst']));
    view.children.splice(boundary >= 0 ? boundary : view.children.length, 0, ...elements);
}
function isViewChild(node: OoxmlXmlNode, namespaceUri: string, localNames: readonly string[]): boolean {
    return node.kind === 'element' && node.name.namespaceUri === namespaceUri && localNames.includes(node.name.localName);
}
function setBooleanAttribute(element: OoxmlXmlElement, name: string, value: boolean | null): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : value ? '1' : '0');
}
function setOptionalAttribute(element: OoxmlXmlElement, name: string, value: string | number | null | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function validateUnsignedInteger(name: string, value: number): void {
    if (!Number.isSafeInteger(value) || value < 0 || value > 0xFFFF_FFFF) {
        throw new TypeError(`XLSX ${name} must be an unsigned 32-bit integer`);
    }
}
function validateNullableUnsignedInteger(name: string, value: number | null | undefined): void {
    if (value !== undefined && value !== null)
        validateUnsignedInteger(name, value);
}
function validateZoom(name: string, value: number | null | undefined): void {
    if (value === 0 && name !== 'zoomScale') return;
    if (value !== undefined && value !== null
        && (!Number.isSafeInteger(value) || value < 10 || value > 400)) {
        throw new TypeError(`XLSX ${name} zoom scale must be an integer between 10 and 400`);
    }
}
function isPanePosition(value: string): value is XlsxWorksheetPanePosition {
    return value === 'topLeft' || value === 'topRight' || value === 'bottomLeft' || value === 'bottomRight';
}
function isPaneState(value: string): value is XlsxWorksheetPaneState {
    return value === 'split' || value === 'frozen' || value === 'frozenSplit';
}
function isViewKind(value: string): value is XlsxWorksheetViewKind {
    return value === 'normal' || value === 'pageBreakPreview' || value === 'pageLayout';
}
