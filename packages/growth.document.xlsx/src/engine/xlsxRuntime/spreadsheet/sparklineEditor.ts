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
import { itemAt } from '@mokrew/contracts/field-values';
import type {
  XlsxSparklineType, XlsxDeleteSparklineGroupEdit, XlsxSetSparklineGroupEdit, XlsxSparklineColor,
  XlsxSparklineColorRole,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { diffXlsxPartState, readXlsxPartTree, snapshotXlsxPartState, writeXlsxPartTree } from '../opc/partTrees.js';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { newXlsxObjectIdentity } from './objectIdentity.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { XLSX_SPARKLINE_EXTENSION_URI, XLSX_SPARKLINE_FORMULA_NAMESPACE, XLSX_SPARKLINE_NAMESPACE, XLSX_SPARKLINE_REVISION_NAMESPACE, validateXlsxSparklineGroup, } from './sparkline.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { requireWorksheetChildOrder, xlsxWorksheetChildOrder } from './worksheetSchema.js';
const COLOR_ELEMENTS: Readonly<Record<XlsxSparklineColorRole, string>> = Object.freeze({
    series: 'colorSeries', negative: 'colorNegative', axis: 'colorAxis', markers: 'colorMarkers',
    first: 'colorFirst', last: 'colorLast', high: 'colorHigh', low: 'colorLow',
});
export function applyXlsxInsertSparklineEdit(entries: Map<string, Uint8Array>, edit: {sheetId:string; source:string; destination:string; type:XlsxSparklineType}) {
    const context = resolveContext(entries, edit.sheetId);
    const input = typeof edit.source === 'string' && sheetRange(edit.source.trim().replace(/^=/u, ''));
    const destination = typeof edit.destination === 'string' && sheetRange(edit.destination.trim());
    const workbook = parseXlsxWorkbookModel(entries);
    const sourceName = input && input.sheet;
    const source = sourceName ? workbook.sheets.find(item => item.name.toLowerCase() === sourceName.toLowerCase()) : context.sheet;
    const width = (range: NonNullable<ReturnType<typeof sheetRange>>) => range.end.column - range.start.column + 1;
    const height = (range: NonNullable<ReturnType<typeof sheetRange>>) => range.end.row - range.start.row + 1;
    if (!input || !destination || source?.kind !== 'worksheet'
        || destination.sheet && destination.sheet.toLowerCase() !== context.sheet.name.toLowerCase()) {
        throw new Error('XLSX sparklines require a local source range and destinations on the selected worksheet');
    }
    const byRow = width(destination) === 1 && height(destination) === height(input);
    const byColumn = height(destination) === 1 && width(destination) === width(input);
    if (!byRow && !byColumn) throw new Error('XLSX sparkline destinations must align with each source row or column');
    const area = width(input) * height(input);
    if (area > 10_000) throw new RangeError('XLSX sparkline input exceeds 10,000 cells');
    const prefix = "'" + source.name.replaceAll("'", "''") + "'!";
    const reference = (row: number,column: number) => sheetColumn(column) + row;
    const sparklines = Array.from({length:height(destination) * width(destination)}, (_,index) => {
        const row = input.start.row + (byRow ? index : 0);
        const column = input.start.column + (byRow ? 0 : index);
        const start = reference(row,column);
        const end = reference(byRow ? row : input.end.row, byRow ? input.end.column : column);
        return {
            targetCell: reference(destination.start.row + (byRow ? index : 0), destination.start.column + (byRow ? 0 : index)),
            dataFormula: prefix + (start === end ? start : start + ':' + end),
        };
    });
    return applyXlsxSetSparklineGroupEdit(entries, { sheetId:edit.sheetId, type:edit.type, sparklines });
}

export function applyXlsxSetSparklineTypeEdit(entries: Map<string, Uint8Array>, edit: {sheetId:string; groupId:string; type:XlsxSparklineType}) {
    if (!['line','column','stacked'].includes(edit.type)) throw new TypeError('Invalid XLSX sparkline type');
    const { model, sheet, spreadsheetNamespace } = resolveContext(entries, edit.sheetId);
    const selected = model.sparklineGroups.find(group => group.id === edit.groupId);
    if (!selected) throw new Error('XLSX sparkline group was not found');
    if (selected.type === edit.type) return;
    const worksheet = openWorksheet(entries, sheet.partPath, spreadsheetNamespace);
    const {container} = sparklineNodes(worksheet.root);
    const target = childOoxmlElements(container, XLSX_SPARKLINE_NAMESPACE, 'sparklineGroup')[selected.index];
    if (!target) throw new Error('XLSX sparkline group XML identity is stale');
    setDefaultedAttribute(target, 'type', edit.type, 'line');
    writeXlsxPartTree(entries, sheet.partPath, worksheet.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
}

export function applyXlsxSetSparklineGroupEdit(entries: Map<string, Uint8Array>, edit: XlsxSetSparklineGroupEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveContext(entries, edit.sheetId);
    validateXlsxSparklineGroup(edit);
    const existing = edit.groupId === undefined
        ? undefined
        : context.model.sparklineGroups.find(({ id }) => id === edit.groupId);
    if (edit.groupId !== undefined && !existing)
        throw new Error(`XLSX sparkline group was not found: ${edit.groupId}`);
    const targets = new Set(edit.sparklines.map(({ targetCell }) => parseXlsxCellRangeReference(targetCell).startCell));
    const conflict = context.model.sparklines.find((sparkline) => sparkline.groupId !== existing?.id && targets.has(sparkline.targetCell));
    if (conflict)
        throw new Error(`XLSX sparkline target cell is already used: ${conflict.targetCell}`);
    const worksheet = openWorksheet(entries, context.sheet.partPath, context.spreadsheetNamespace);
    const container = ensureSparklineContainer(worksheet.root, context.spreadsheetNamespace);
    const groups = childOoxmlElements(container, XLSX_SPARKLINE_NAMESPACE, 'sparklineGroup');
    const target = existing && groups[existing.index];
    if (existing && !target)
        throw new Error('XLSX sparkline group XML identity is stale');
    retainXlsxSparklineGroupIdentities(worksheet.root, context.model.sparklineGroups, groups);
    const uid = existing?.uid ?? newXlsxObjectIdentity(entries);
    const replacement = createGroupElement(worksheet.root, edit, uid);
    if (target)
        container.children.splice(container.children.indexOf(target), 1, replacement);
    else
        container.children.push(replacement);
    ensureIgnorablePrefix(worksheet.root, ensureNamespace(worksheet.root, 'x14', XLSX_SPARKLINE_NAMESPACE));
    ensureIgnorablePrefix(worksheet.root, ensureNamespace(worksheet.root, 'xr2', XLSX_SPARKLINE_REVISION_NAMESPACE));
    writeXlsxPartTree(entries, context.sheet.partPath, worksheet.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
export function applyXlsxDeleteSparklineGroupEdit(entries: Map<string, Uint8Array>, edit: XlsxDeleteSparklineGroupEdit): readonly string[] {
    const before = snapshotXlsxPartState(entries);
    const context = resolveContext(entries, edit.sheetId);
    const existing = context.model.sparklineGroups.find(({ id }) => id === edit.groupId);
    if (!existing)
        throw new Error(`XLSX sparkline group was not found: ${edit.groupId}`);
    const worksheet = openWorksheet(entries, context.sheet.partPath, context.spreadsheetNamespace);
    const {extensionList,extension,container} = sparklineNodes(worksheet.root);
    const groups = childOoxmlElements(container, XLSX_SPARKLINE_NAMESPACE, 'sparklineGroup');
    const target = groups[existing.index];
    if (!target)
        throw new Error('XLSX sparkline group XML identity is stale');
    retainXlsxSparklineGroupIdentities(worksheet.root, context.model.sparklineGroups, groups);
    container.children.splice(container.children.indexOf(target), 1);
    if (groups.length === 1) {
        extension.children.splice(extension.children.indexOf(container), 1);
        if (childOoxmlElements(extension).length === 0)
            extensionList.children.splice(extensionList.children.indexOf(extension), 1);
        if (childOoxmlElements(extensionList).length === 0)
            worksheet.root.children.splice(worksheet.root.children.indexOf(extensionList), 1);
    }
    writeXlsxPartTree(entries, context.sheet.partPath, worksheet.document);
    parseXlsxWorksheetModel(entries, edit.sheetId);
    return Object.freeze(diffXlsxPartState(before, entries));
}
function resolveContext(entries: Map<string, Uint8Array>, sheetId: string) {
    if (!sheetId)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose sparklines: ${sheet.name}`);
    return { sheet, model: parseXlsxWorksheetModel(entries, sheetId), spreadsheetNamespace: inspection.profile.spreadsheetml };
}
function openWorksheet(entries: Map<string, Uint8Array>, partPath: string, namespaceUri: string) {
    const document = readXlsxPartTree(entries, partPath);
    const roots = document.children.filter((node) => node.kind === 'element');
    if (roots.length !== 1 || itemAt(roots, 0).name.namespaceUri !== namespaceUri || itemAt(roots, 0).name.localName !== 'worksheet') {
        throw new Error(`XLSX worksheet root is invalid: ${partPath}`);
    }
    return { document, root: itemAt(roots, 0) };
}
function ensureSparklineContainer(root: OoxmlXmlElement, spreadsheetNamespace: string): OoxmlXmlElement {
    let extensionList = firstOoxmlElement(root, spreadsheetNamespace, 'extLst');
    if (!extensionList) {
        extensionList = ooxmlElement(ooxmlName(root.name.prefix, 'extLst', spreadsheetNamespace));
        const order = requireWorksheetChildOrder('extLst');
        const insertion = root.children.findIndex((node) => node.kind === 'element'
            && node.name.namespaceUri === spreadsheetNamespace
            && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
        root.children.splice(insertion >= 0 ? insertion : root.children.length, 0, extensionList);
    }
    let extension = sparklineExtension(extensionList, spreadsheetNamespace);
    if (!extension) {
        extension = ooxmlElement(ooxmlName(extensionList.name.prefix, 'ext', spreadsheetNamespace), [
            { name: ooxmlName('', 'uri', ''), value: XLSX_SPARKLINE_EXTENSION_URI },
        ]);
        extensionList.children.push(extension);
    }
    let container = childOoxmlElements(extension, XLSX_SPARKLINE_NAMESPACE, 'sparklineGroups')[0];
    if (!container) {
        const x14Prefix = ensureNamespace(root, 'x14', XLSX_SPARKLINE_NAMESPACE);
        container = ooxmlElement(ooxmlName(x14Prefix, 'sparklineGroups', XLSX_SPARKLINE_NAMESPACE));
        extension.children.push(container);
    }
    return container;
}
function sparklineNodes(root: OoxmlXmlElement) {
    const ns = root.name.namespaceUri;
    const extensionList = firstOoxmlElement(root, ns, 'extLst');
    const extension = extensionList && sparklineExtension(extensionList, ns);
    const container = extension && firstOoxmlElement(extension, XLSX_SPARKLINE_NAMESPACE, 'sparklineGroups');
    if (!extensionList || !extension || !container) throw new Error('XLSX sparkline group XML identity is stale');
    return {extensionList,extension,container};
}
function sparklineExtension(extensionList: OoxmlXmlElement, spreadsheetNamespace: string): OoxmlXmlElement | undefined {
    return childOoxmlElements(extensionList, spreadsheetNamespace, 'ext').find((extension) => getOoxmlAttribute(extension, undefined, 'uri')?.toUpperCase() === XLSX_SPARKLINE_EXTENSION_URI);
}
function createGroupElement(root: OoxmlXmlElement, edit: XlsxSetSparklineGroupEdit, uid: string): OoxmlXmlElement {
    const x14Prefix = ensureNamespace(root, 'x14', XLSX_SPARKLINE_NAMESPACE);
    const xmPrefix = ensureNamespace(root, 'xm', XLSX_SPARKLINE_FORMULA_NAMESPACE);
    const revisionPrefix = ensureNamespace(root, 'xr2', XLSX_SPARKLINE_REVISION_NAMESPACE);
    const group = ooxmlElement(ooxmlName(x14Prefix, 'sparklineGroup', XLSX_SPARKLINE_NAMESPACE));
    setDefaultedAttribute(group, 'type', edit.type, 'line');
    setNullableNumber(group, 'manualMax', edit.manualMax);
    setNullableNumber(group, 'manualMin', edit.manualMin);
    setDefaultedNumber(group, 'lineWeight', edit.lineWeight, 0.75);
    setTrueAttribute(group, 'dateAxis', edit.dateAxis);
    setDefaultedAttribute(group, 'displayEmptyCellsAs', edit.displayEmptyCellsAs, 'zero');
    for (const name of ['markers', 'high', 'low', 'first', 'last', 'negative', 'displayXAxis', 'displayHidden']) {
        setTrueAttribute(group, name, edit[name as keyof typeof edit] as boolean);
    }
    setDefaultedAttribute(group, 'minAxisType', edit.minAxisType, 'individual');
    setDefaultedAttribute(group, 'maxAxisType', edit.maxAxisType, 'individual');
    setTrueAttribute(group, 'rightToLeft', edit.rightToLeft);
    setOoxmlAttribute(group, ooxmlName(revisionPrefix, 'uid', XLSX_SPARKLINE_REVISION_NAMESPACE), uid);
    for (const role of Object.keys(COLOR_ELEMENTS)) {
        const color = edit.colors?.[role as keyof NonNullable<typeof edit.colors>];
        if (color)
            group.children.push(createColorElement(x14Prefix, COLOR_ELEMENTS[role as keyof typeof COLOR_ELEMENTS], color));
    }
    if (edit.dateAxisFormula !== undefined && edit.dateAxisFormula !== null) {
        group.children.push(textElement(xmPrefix, 'f', XLSX_SPARKLINE_FORMULA_NAMESPACE, edit.dateAxisFormula));
    }
    const sparklines = ooxmlElement(ooxmlName(x14Prefix, 'sparklines', XLSX_SPARKLINE_NAMESPACE));
    for (const item of edit.sparklines) {
        const sparkline = ooxmlElement(ooxmlName(x14Prefix, 'sparkline', XLSX_SPARKLINE_NAMESPACE));
        if (item.dataFormula !== undefined && item.dataFormula !== null) {
            sparkline.children.push(textElement(xmPrefix, 'f', XLSX_SPARKLINE_FORMULA_NAMESPACE, item.dataFormula));
        }
        const target = parseXlsxCellRangeReference(item.targetCell).startCell;
        const sqref = textElement(xmPrefix, 'sqref', XLSX_SPARKLINE_FORMULA_NAMESPACE, target);
        for (const name of ['edited', 'split', 'adjusted', 'adjust']) {
            if (item.referenceState?.[name as keyof NonNullable<typeof item.referenceState>])
                setOoxmlAttribute(sqref, ooxmlName('', name, ''), '1');
        }
        sparkline.children.push(sqref);
        sparklines.children.push(sparkline);
    }
    group.children.push(sparklines);
    return group;
}
function createColorElement(prefix: string, localName: string, color: XlsxSparklineColor): OoxmlXmlElement {
    const element = ooxmlElement(ooxmlName(prefix, localName, XLSX_SPARKLINE_NAMESPACE));
    if (color.rgb !== undefined)
        setOoxmlAttribute(element, ooxmlName('', 'rgb', ''), color.rgb.toUpperCase());
    if (color.theme !== undefined)
        setOoxmlAttribute(element, ooxmlName('', 'theme', ''), String(color.theme));
    if (color.indexed !== undefined)
        setOoxmlAttribute(element, ooxmlName('', 'indexed', ''), String(color.indexed));
    if (color.tint !== undefined)
        setOoxmlAttribute(element, ooxmlName('', 'tint', ''), String(color.tint));
    return element;
}
function textElement(prefix: string, localName: string, namespaceUri: string, value: string): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [], [{ kind: 'text', value }]);
}
export function retainXlsxSparklineGroupIdentities(root: OoxmlXmlElement | undefined, groups: readonly {index: number; uid?: string}[], existingElements: OoxmlXmlElement[] | undefined) {
    if (!groups.length) return;
    if (!root) throw new Error('XLSX worksheet root is missing');
    const elements = existingElements ?? childOoxmlElements(sparklineNodes(root).container, XLSX_SPARKLINE_NAMESPACE, 'sparklineGroup');
    for (const { index, uid } of groups) {
        const node = itemAt(elements, index);
        if (getOoxmlAttribute(node, XLSX_SPARKLINE_REVISION_NAMESPACE, 'uid') === undefined) {
            const prefix = ensureNamespace(root, 'xr2', XLSX_SPARKLINE_REVISION_NAMESPACE);
            ensureIgnorablePrefix(root, prefix);
            setOoxmlAttribute(node, ooxmlName(prefix, 'uid', XLSX_SPARKLINE_REVISION_NAMESPACE), uid);
        }
    }
}
function setDefaultedAttribute(element: OoxmlXmlElement, name: string, value: string | undefined, fallback: string): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === undefined || value === fallback ? undefined : value);
}
function setDefaultedNumber(element: OoxmlXmlElement, name: string, value: number | undefined, fallback: number): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === undefined || value === fallback ? undefined : String(value));
}
function setNullableNumber(element: OoxmlXmlElement, name: string, value: number | null | undefined): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null || value === undefined ? undefined : String(value));
}
function setTrueAttribute(element: OoxmlXmlElement, name: string, value: boolean | undefined): void {
    setOoxmlAttribute(element, ooxmlName('', name, ''), value ? '1' : undefined);
}
function ensureNamespace(root: OoxmlXmlElement, preferred: string, namespaceUri: string): string {
    const existing = root.attributes.find(({ name, value }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && value === namespaceUri);
    if (existing)
        return existing.name.localName;
    let prefix = preferred;
    let suffix = 2;
    while (root.attributes.some(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns && name.localName === prefix)) {
        prefix = `${preferred}${suffix++}`;
    }
    root.attributes.push({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: namespaceUri });
    return prefix;
}
function ensureIgnorablePrefix(root: OoxmlXmlElement, prefix: string): void {
    const mcPrefix = ensureNamespace(root, 'mc', OOXML_NAMESPACE.markupCompatibility);
    const raw = getOoxmlAttribute(root, OOXML_NAMESPACE.markupCompatibility, 'Ignorable') ?? '';
    const prefixes = new Set(raw.trim().split(/\s+/u).filter(Boolean));
    prefixes.add(prefix);
    setOoxmlAttribute(root, ooxmlName(mcPrefix, 'Ignorable', OOXML_NAMESPACE.markupCompatibility), [...prefixes].join(' '));
}
