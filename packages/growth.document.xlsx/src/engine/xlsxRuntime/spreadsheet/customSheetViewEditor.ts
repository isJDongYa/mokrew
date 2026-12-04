// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/customSheetViewEditor.mjs
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { childOoxmlElements, firstOoxmlElement, ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { formatXlsxCellReference, parseXlsxCellReference, parseXlsxSequenceOfReferences } from './cellReference.js';
import { parseXlsxCustomSheetViews } from './customSheetView.js';
import { buildXlsxAutoFilterElement } from './filterEditor.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { buildXlsxHeaderFooterElement, buildXlsxPageBreaksElement, buildXlsxPageMarginsElement, buildXlsxPageSetupElement, buildXlsxPrintOptionsElement, } from './worksheetPrint.js';
export function applyXlsxSetCustomSheetViewsEdit(entries, edit) {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.views !== null && (!Array.isArray(edit.views) || edit.views.length === 0)) {
        throw new TypeError('XLSX custom sheet views must be a non-empty array or null');
    }
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose custom sheet views: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const source = readArchiveText(entries, sheet.partPath);
    const document = parseOoxmlXml(source, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'customSheetViews');
    const extensions = new Map();
    if (existing) {
        for (const view of childOoxmlElements(existing, inspection.profile.spreadsheetml, 'customSheetView')) {
            const guid = view.attributes.find(({ name }) => name.namespaceUri === '' && name.localName === 'guid')?.value;
            const extension = firstOoxmlElement(view, inspection.profile.spreadsheetml, 'extLst');
            if (guid && extension)
                extensions.set(guid.toUpperCase(), extension);
        }
        root.children.splice(root.children.indexOf(existing), 1);
    }
    if (edit.views) {
        const container = ooxmlElement(ooxmlName(root.name.prefix, 'customSheetViews', inspection.profile.spreadsheetml));
        container.children = edit.views.map((view) => buildCustomView(entries, view, {
            prefix: root.name.prefix,
            namespaceUri: inspection.profile.spreadsheetml,
            worksheetPart: sheet.partPath,
            relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
            documentRelationshipNamespace: inspection.profile.documentRelationships,
            extension: extensions.get(view.guid.toUpperCase()),
        }));
        parseXlsxCustomSheetViews(entries, container, {
            namespaceUri: inspection.profile.spreadsheetml,
            stableSheetId: edit.sheetId,
            worksheetPart: sheet.partPath,
            relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
            documentRelationshipNamespace: inspection.profile.documentRelationships,
            workbookViewGuids: new Set(workbook.customWorkbookViews.map(({ guid }) => guid.toUpperCase())),
        });
        insertWorksheetElement(root, inspection.profile.spreadsheetml, container);
    }
    const serialized = serializeOoxmlXml(document);
    if (serialized === source)
        return Object.freeze([]);
    writeArchiveText(entries, sheet.partPath, serialized);
    return Object.freeze([sheet.partPath]);
}
function buildCustomView(entries, edit, context) {
    if (!edit || typeof edit !== 'object')
        throw new TypeError('XLSX custom sheet view must be an object');
    const element = ooxmlElement(ooxmlName(context.prefix, 'customSheetView', context.namespaceUri));
    const values = [
        ['guid', edit.guid], ['scale', edit.scale], ['colorId', edit.colorId],
        ['showPageBreaks', edit.showPageBreaks], ['showFormulas', edit.showFormulas], ['showGridLines', edit.showGridLines],
        ['showRowCol', edit.showRowColumnHeaders], ['outlineSymbols', edit.showOutlineSymbols], ['zeroValues', edit.showZeros],
        ['fitToPage', edit.fitToPage], ['printArea', edit.printArea], ['filter', edit.filter],
        ['showAutoFilter', edit.showAutoFilter], ['hiddenRows', edit.hiddenRows], ['hiddenColumns', edit.hiddenColumns],
        ['state', edit.state], ['filterUnique', edit.filterUnique], ['view', edit.view], ['showRuler', edit.showRuler],
        ['topLeftCell', edit.topLeftCell ? formatXlsxCellReference(parseXlsxCellReference(edit.topLeftCell)) : undefined],
    ];
    for (const [name, value] of values)
        setValue(element, name, value);
    if (edit.pane) {
        const pane = ooxmlElement(ooxmlName(context.prefix, 'pane', context.namespaceUri));
        for (const [name, value] of [['xSplit', edit.pane.xSplit], ['ySplit', edit.pane.ySplit],
            ['topLeftCell', edit.pane.topLeftCell], ['activePane', edit.pane.activePane], ['state', edit.pane.state]]) {
            setValue(pane, name, value);
        }
        element.children.push(pane);
    }
    if (edit.selection) {
        const ranges = edit.selection.ranges ?? ['A1'];
        const selection = ooxmlElement(ooxmlName(context.prefix, 'selection', context.namespaceUri));
        setValue(selection, 'pane', edit.selection.pane);
        setValue(selection, 'activeCell', edit.selection.activeCell
            ? formatXlsxCellReference(parseXlsxCellReference(edit.selection.activeCell)) : undefined);
        setValue(selection, 'activeCellId', edit.selection.activeCellId);
        setValue(selection, 'sqref', parseXlsxSequenceOfReferences(ranges.join(' ')).join(' '));
        element.children.push(selection);
    }
    if (edit.rowBreaks)
        element.children.push(buildXlsxPageBreaksElement(context.prefix, context.namespaceUri, 'row', edit.rowBreaks));
    if (edit.columnBreaks)
        element.children.push(buildXlsxPageBreaksElement(context.prefix, context.namespaceUri, 'column', edit.columnBreaks));
    if (edit.pageMargins)
        element.children.push(buildXlsxPageMarginsElement(context.prefix, context.namespaceUri, edit.pageMargins));
    if (edit.printOptions)
        element.children.push(buildXlsxPrintOptionsElement(context.prefix, context.namespaceUri, edit.printOptions));
    if (edit.pageSetup)
        element.children.push(buildXlsxPageSetupElement(entries, context.prefix, context.namespaceUri, edit.pageSetup, context));
    if (edit.headerFooter)
        element.children.push(buildXlsxHeaderFooterElement(context.prefix, context.namespaceUri, edit.headerFooter));
    if (edit.autoFilter)
        element.children.push(buildXlsxAutoFilterElement(context.prefix, context.namespaceUri, edit.autoFilter));
    if (context.extension)
        element.children.push(context.extension);
    return element;
}
function setValue(element, name, value) {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), typeof value === 'boolean' ? (value ? '1' : '0') : String(value));
}
function insertWorksheetElement(root, namespaceUri, element) {
    const order = xlsxWorksheetChildOrder(element.name.localName);
    const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
