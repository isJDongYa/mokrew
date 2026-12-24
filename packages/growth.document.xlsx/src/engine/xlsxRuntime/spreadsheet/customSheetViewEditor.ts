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
import { requireWorksheetChildOrder } from './worksheetSchema.js';
import { isList } from './array.js';
import type { XlsxCustomSheetViewEdit, XlsxSetCustomSheetViewsEdit } from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, firstOoxmlElement, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { setDataTypeIcons } from './viewDataIcons.js';
import { viewCell, worksheetSelection } from './worksheetSelection.js';
import { parseXlsxCustomSheetViews } from './customSheetView.js';
import { buildXlsxAutoFilterElement } from './filterEditor.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { buildXlsxHeaderFooterElement, buildXlsxPageBreaksElement, buildXlsxPageMarginsElement, buildXlsxPageSetupElement, buildXlsxPrintOptionsElement, } from './worksheetPrint.js';
export function applyXlsxSetCustomSheetViewsEdit(entries: Map<string, Uint8Array>, edit: XlsxSetCustomSheetViewsEdit): readonly string[] {
    if (!edit.sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    if (edit.views !== null && (!isList(edit.views) || edit.views.length === 0)) {
        throw new TypeError('XLSX custom sheet views must be a non-empty array or null');
    }
    const inspection = inspectXlsxPackage(entries);
    const workbook = parseXlsxWorkbookModel(entries);
    const sheet = workbook.sheets.find(({ id }: { id: string }) => id === edit.sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${edit.sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose custom sheet views: ${sheet.name}`);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    const document = readXlsxPartTree(entries, sheet.partPath);
    const root = document.children.find((node) => node.kind === 'element');
    if (!root || root.name.namespaceUri !== inspection.profile.spreadsheetml || root.name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${sheet.partPath}`);
    }
    const existing = firstOoxmlElement(root, inspection.profile.spreadsheetml, 'customSheetViews');
    const extensions = new Map<string, OoxmlXmlElement>();
    if (existing) {
        for (const view of childOoxmlElements(existing, inspection.profile.spreadsheetml, 'customSheetView')) {
            const guid = view.attributes.find(({ name }) => name.namespaceUri === '' && name.localName === 'guid')?.value;
            const extension = firstOoxmlElement(view, inspection.profile.spreadsheetml, 'extLst');
            if (guid && extension && !edit.append) {
                // The replacement view may use the worksheet prefix. Rebind only
                // inherited declarations on the detached subtree, nearest first.
                const copy = cloneOoxmlNode(extension);
                inheritNamespaces(copy, view);
                inheritNamespaces(copy, existing);
                extensions.set(guid.toUpperCase(), copy);
            }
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
            ...optionalField('extension', extensions.get(view.guid.toUpperCase())),
        }));
        if (edit.append === true && existing) {
            // Leave any prefix bindings on the retained views. New views
            // must not inherit a prefix locally redefined by the old container.
            for (const view of childOoxmlElements(existing, inspection.profile.spreadsheetml, 'customSheetView'))
                inheritNamespaces(view, existing);
            container.children.unshift(...existing.children);
        }
        parseXlsxCustomSheetViews(entries, container, {
            namespaceUri: inspection.profile.spreadsheetml,
            stableSheetId: edit.sheetId,
            worksheetPart: sheet.partPath,
            relationshipAttributeNamespace: inspection.profile.relationshipAttributes,
            documentRelationshipNamespace: inspection.profile.documentRelationships,
            workbookViewGuids: new Set(workbook.customWorkbookViews.map(({ guid }: { guid: string }) => guid.toUpperCase())),
        });
        insertWorksheetElement(root, inspection.profile.spreadsheetml, container);
    }
    if (!writeXlsxPartTree(entries, sheet.partPath, document))
        return Object.freeze([]);
    return Object.freeze([sheet.partPath]);
}
function inheritNamespaces(target: OoxmlXmlElement, ancestor: OoxmlXmlElement) {
    for (const {name, value} of ancestor.attributes) {
        if (name.namespaceUri === OOXML_NAMESPACE.xmlns &&
            !target.attributes.some(a => a.name.qualifiedName === name.qualifiedName))
            setOoxmlAttribute(target, name, value);
    }
}
function buildCustomView(entries: Map<string, Uint8Array>, edit: XlsxCustomSheetViewEdit, context: Readonly<{
    prefix: string;
    namespaceUri: string;
    worksheetPart: string;
    relationshipAttributeNamespace: string;
    documentRelationshipNamespace: string;
    extension?: OoxmlXmlElement;
  }>): OoxmlXmlElement {
    if (!edit || typeof edit !== 'object')
        throw new TypeError('XLSX custom sheet view must be an object');
    const element = ooxmlElement(ooxmlName(context.prefix, 'customSheetView', context.namespaceUri));
    const values: readonly [string, string | number | boolean | undefined][] = [
        ['guid', edit.guid], ['scale', edit.scale], ['colorId', edit.colorId],
        ['showPageBreaks', edit.showPageBreaks], ['showFormulas', edit.showFormulas], ['showGridLines', edit.showGridLines],
        ['showRowCol', edit.showRowColumnHeaders], ['outlineSymbols', edit.showOutlineSymbols], ['zeroValues', edit.showZeros],
        ['fitToPage', edit.fitToPage], ['printArea', edit.printArea], ['filter', edit.filter],
        ['showAutoFilter', edit.showAutoFilter], ['hiddenRows', edit.hiddenRows], ['hiddenColumns', edit.hiddenColumns],
        ['state', edit.state], ['filterUnique', edit.filterUnique], ['view', edit.view], ['showRuler', edit.showRuler],
        ['topLeftCell', edit.topLeftCell ? viewCell(edit.topLeftCell) : undefined],
    ];
    for (const [name, value] of values)
        setValue(element, name, value);
    if (edit.pane) {
        const pane = ooxmlElement(ooxmlName(context.prefix, 'pane', context.namespaceUri));
        for (const [name, value] of [['xSplit', edit.pane.xSplit], ['ySplit', edit.pane.ySplit],
            ['topLeftCell', edit.pane.topLeftCell === undefined ? undefined : viewCell(edit.pane.topLeftCell)], ['activePane', edit.pane.activePane], ['state', edit.pane.state]] as const) {
            setValue(pane, name, value);
        }
        element.children.push(pane);
    }
    if (edit.selection) {
        const view = worksheetSelection(edit.selection);
        const selection = ooxmlElement(ooxmlName(context.prefix, 'selection', context.namespaceUri));
        setValue(selection, 'pane', view.pane);
        setValue(selection, 'activeCell', view.activeCell);
        setValue(selection, 'activeCellId', view.activeCellId);
        setValue(selection, 'sqref', view.ranges.join(' '));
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
    if (edit.showDataTypeIcons !== undefined)
        setDataTypeIcons(element, edit.showDataTypeIcons);
    return element;
}
function setValue(element: OoxmlXmlElement, name: string, value: string | number | boolean | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), typeof value === 'boolean' ? (value ? '1' : '0') : String(value));
}
function insertWorksheetElement(root: OoxmlXmlElement, namespaceUri: string, element: OoxmlXmlElement): void {
    const order = requireWorksheetChildOrder(element.name.localName);
    const index = root.children.findIndex((node) => node.kind === 'element' && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(index < 0 ? root.children.length : index, 0, element);
}
