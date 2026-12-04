// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/worksheetViewEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference, parseXlsxCellReference, parseXlsxSequenceOfReferences, formatXlsxCellReference, } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel, } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE } from './metadata.js';
export function applyXlsxWorksheetPropertiesEdit(entries, edit) {
    validatePropertiesEdit(edit);
    const target = worksheetEditTarget(entries, edit.sheetId);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const source = readArchiveText(entries, target.partPath);
    const { document, root } = worksheetDocument(source, target.partPath, target.namespaceUri);
    const hasMutation = edit.fitToPage !== undefined || PROPERTY_ATTRIBUTE_NAMES.some(([field]) => edit[field] !== undefined);
    if (!hasMutation)
        return Object.freeze([]);
    const properties = ensureWorksheetChild(root, target.namespaceUri, 'sheetPr');
    for (const [field, attribute, kind] of PROPERTY_ATTRIBUTE_NAMES) {
        const value = edit[field];
        if (value === undefined)
            continue;
        if (kind === 'boolean')
            setBooleanAttribute(properties, attribute, value);
        else
            setOoxmlAttribute(properties, ooxmlName('', attribute, ''), value === null ? undefined : String(value));
    }
    if (edit.fitToPage !== undefined) {
        if (edit.fitToPage !== null && typeof edit.fitToPage !== 'boolean') throw new TypeError('XLSX fitToPage must be a boolean or null');
        let pageOptions = firstOoxmlElement(properties, target.namespaceUri, 'pageSetUpPr');
        if (!pageOptions && edit.fitToPage !== null) {
            pageOptions = ooxmlElement(ooxmlName(properties.name.prefix, 'pageSetUpPr', target.namespaceUri));
            properties.children.push(pageOptions);
        }
        if (pageOptions) setBooleanAttribute(pageOptions, 'fitToPage', edit.fitToPage);
    }
    return writeIfChanged(entries, target.partPath, source, serializeOoxmlXml(document));
}
export function applyXlsxWorksheetTabColorEdit(entries, { sheetId, rgb }) {
    if (rgb !== null && (typeof rgb !== 'string' || !/^[0-9A-Fa-f]{8}$/u.test(rgb))) {
        throw new TypeError('XLSX worksheet tab color requires eight ARGB digits');
    }
    const target = worksheetEditTarget(entries, sheetId);
    const source = readArchiveText(entries, target.partPath);
    const { document, root } = worksheetDocument(source, target.partPath, target.namespaceUri);
    const current = firstOoxmlElement(root, target.namespaceUri, 'sheetPr');
    if (rgb === null && !current) return [];
    const properties = current ?? ensureWorksheetChild(root, target.namespaceUri, 'sheetPr');
    const old = firstOoxmlElement(properties, target.namespaceUri, 'tabColor');
    if (old) properties.children.splice(properties.children.indexOf(old), 1);
    if (rgb !== null) properties.children.unshift(ooxmlElement(ooxmlName(properties.name.prefix, 'tabColor', target.namespaceUri), [
        { name: ooxmlName('', 'rgb', ''), value: rgb.toUpperCase() },
    ]));
    return writeIfChanged(entries, target.partPath, source, serializeOoxmlXml(document));
}
export function applyXlsxWorksheetViewStateEdit(entries, edit) {
    validateViewEdit(edit);
    const target = worksheetEditTarget(entries, edit.sheetId);
    const workbook = parseXlsxWorkbookModel(entries);
    if (edit.workbookViewId >= Math.max(1, workbook.views.length)) {
        throw new Error(`XLSX sheetView workbookViewId does not identify a workbook view: ${edit.workbookViewId}`);
    }
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const source = readArchiveText(entries, target.partPath);
    const { document, root } = worksheetDocument(source, target.partPath, target.namespaceUri);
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
    setOptionalAttribute(view, 'topLeftCell', edit.topLeftCell);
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
        setShowDataTypeIcons(root, view, target.namespaceUri, edit.showDataTypeIcons);
    }
    return writeIfChanged(entries, target.partPath, source, serializeOoxmlXml(document));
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
]);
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
]);
function setShowDataTypeIcons(worksheet, view, spreadsheetNamespace, visible) {
    let extensionList = childOoxmlElements(view, spreadsheetNamespace, 'extLst')[0];
    if (!extensionList) {
        extensionList = ooxmlElement(ooxmlName(view.name.prefix, 'extLst', spreadsheetNamespace));
        view.children.push(extensionList);
    }
    const matching = childOoxmlElements(extensionList, spreadsheetNamespace, 'ext').filter((extension) => childOoxmlElements(extension, XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE, 'showDataTypeIcons').length > 0);
    if (matching.length > 1)
        throw new Error('XLSX sheet view contains duplicate showDataTypeIcons extensions');
    let extension = matching[0];
    if (!extension) {
        extension = ooxmlElement(ooxmlName(extensionList.name.prefix, 'ext', spreadsheetNamespace), [
            { name: ooxmlName('', 'uri', ''), value: XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE },
        ]);
        extensionList.children.push(extension);
    }
    const declarations = childOoxmlElements(extension, XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE, 'showDataTypeIcons');
    if (declarations.length > 1)
        throw new Error('XLSX showDataTypeIcons extension is duplicated');
    const declaration = declarations[0] ?? ooxmlElement(ooxmlName('sdti', 'showDataTypeIcons', XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE));
    if (!declarations[0])
        extension.children.push(declaration);
    setBooleanAttribute(declaration, 'visible', visible);
    const namespaceAttribute = worksheet.attributes.find(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.localName === 'sdti');
    if (namespaceAttribute && namespaceAttribute.value !== XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE) {
        throw new Error('XLSX sdti namespace prefix is already assigned to another namespace');
    }
    if (!namespaceAttribute)
        worksheet.attributes.push({
            name: ooxmlName('xmlns', 'sdti', OOXML_NAMESPACE.xmlns),
            value: XLSX_SHOW_DATA_TYPE_ICONS_NAMESPACE,
        });
}
function validatePropertiesEdit(edit) {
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
function validateViewEdit(edit) {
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
        parseXlsxCellReference(edit.topLeftCell);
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
        if (!Array.isArray(edit.selections))
            throw new TypeError('XLSX sheet selections must be an array');
        const panes = new Set();
        for (const selection of edit.selections) {
            validateSelection(selection);
            const pane = selection.pane ?? 'topLeft';
            if (panes.has(pane))
                throw new TypeError(`Duplicate XLSX selection pane: ${pane}`);
            panes.add(pane);
        }
    }
}
function validatePane(pane) {
    for (const [name, value] of Object.entries({ xSplit: pane.xSplit, ySplit: pane.ySplit })) {
        if (value !== undefined && (!Number.isFinite(value) || value < 0)) {
            throw new TypeError(`XLSX pane ${name} must be a finite non-negative number`);
        }
    }
    if (pane.topLeftCell !== undefined)
        parseXlsxCellReference(pane.topLeftCell);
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
function validateSelection(selection) {
    if (!selection || typeof selection !== 'object')
        throw new TypeError('XLSX selection must be an object');
    if (selection.pane !== undefined && !isPanePosition(selection.pane)) {
        throw new TypeError(`XLSX selection pane is invalid: ${selection.pane}`);
    }
    if (selection.activeCell !== undefined)
        parseXlsxCellReference(selection.activeCell);
    if (selection.activeCellId !== undefined)
        validateUnsignedInteger('selection activeCellId', selection.activeCellId);
    const ranges = selection.ranges === undefined
        ? ['A1']
        : selection.ranges.map((range) => parseXlsxCellRangeReference(range).reference);
    if (ranges.length === 0)
        throw new TypeError('XLSX selection ranges must not be empty');
    if ((selection.activeCellId ?? 0) >= ranges.length) {
        throw new TypeError('XLSX selection activeCellId exceeds ranges count');
    }
}
function worksheetEditTarget(entries, sheetId) {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose worksheet view state: ${sheet.name}`);
    return { partPath: sheet.partPath, namespaceUri: inspection.profile.spreadsheetml };
}
function worksheetDocument(source, partPath, namespaceUri) {
    const document = parseOoxmlXml(source, partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== namespaceUri || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return { document, root };
}
function ensureWorksheetChild(root, namespaceUri, localName) {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
        return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const desiredOrder = xlsxWorksheetChildOrder(localName);
    const insertionIndex = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > desiredOrder);
    root.children.splice(insertionIndex >= 0 ? insertionIndex : root.children.length, 0, element);
    return element;
}
function createSheetView(sheetViews, views, namespaceUri, workbookViewId) {
    const view = ooxmlElement(ooxmlName(sheetViews.name.prefix, 'sheetView', namespaceUri), [{ name: ooxmlName('', 'workbookViewId', ''), value: String(workbookViewId) }]);
    const next = views.find((candidate) => Number(getOoxmlAttribute(candidate, undefined, 'workbookViewId')) > workbookViewId);
    const before = next ?? childOoxmlElements(sheetViews, namespaceUri, 'extLst')[0];
    const index = before ? sheetViews.children.indexOf(before) : -1;
    sheetViews.children.splice(index >= 0 ? index : sheetViews.children.length, 0, view);
    return view;
}
function setPane(view, namespaceUri, edit) {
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
    setOptionalAttribute(pane, 'topLeftCell', edit.topLeftCell);
    setOptionalAttribute(pane, 'activePane', edit.activePane);
    setOptionalAttribute(pane, 'state', edit.state);
}
function setSelections(view, namespaceUri, selections) {
    view.children = view.children.filter((node) => !isViewChild(node, namespaceUri, ['selection']));
    const elements = selections.map((selection) => {
        const ranges = selection.ranges ?? ['A1'];
        return ooxmlElement(ooxmlName(view.name.prefix, 'selection', namespaceUri), [
            { name: ooxmlName('', 'pane', ''), value: selection.pane ?? 'topLeft' },
            { name: ooxmlName('', 'activeCell', ''), value: selection.activeCell === undefined
                    ? 'A1'
                    : formatXlsxCellReference(parseXlsxCellReference(selection.activeCell)) },
            { name: ooxmlName('', 'activeCellId', ''), value: String(selection.activeCellId ?? 0) },
            { name: ooxmlName('', 'sqref', ''), value: parseXlsxSequenceOfReferences(ranges.join(' ')).join(' ') },
        ]);
    });
    const boundary = view.children.findIndex((node) => isViewChild(node, namespaceUri, ['pivotSelection', 'extLst']));
    view.children.splice(boundary >= 0 ? boundary : view.children.length, 0, ...elements);
}
function isViewChild(node, namespaceUri, localNames) {
    return node.kind === 'element' && node.name.namespaceUri === namespaceUri && localNames.includes(node.name.localName);
}
function setBooleanAttribute(element, name, value) {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : value ? '1' : '0');
}
function setOptionalAttribute(element, name, value) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function validateUnsignedInteger(name, value) {
    if (!Number.isSafeInteger(value) || value < 0 || value > 0xFFFF_FFFF) {
        throw new TypeError(`XLSX ${name} must be an unsigned 32-bit integer`);
    }
}
function validateNullableUnsignedInteger(name, value) {
    if (value !== undefined && value !== null)
        validateUnsignedInteger(name, value);
}
function validateZoom(name, value) {
    if (value !== undefined && value !== null
        && (!Number.isSafeInteger(value) || value < 10 || value > 400)) {
        throw new TypeError(`XLSX ${name} zoom scale must be an integer between 10 and 400`);
    }
}
function isPanePosition(value) {
    return value === 'topLeft' || value === 'topRight' || value === 'bottomLeft' || value === 'bottomRight';
}
function isPaneState(value) {
    return value === 'split' || value === 'frozen' || value === 'frozenSplit';
}
function isViewKind(value) {
    return value === 'normal' || value === 'pageBreakPreview' || value === 'pageLayout';
}
function writeIfChanged(entries, partPath, source, serialized) {
    if (source === serialized)
        return Object.freeze([]);
    writeArchiveText(entries, partPath, serialized);
    return Object.freeze([partPath]);
}
