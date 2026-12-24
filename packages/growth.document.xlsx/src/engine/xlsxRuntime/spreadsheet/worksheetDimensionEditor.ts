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
import { itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type {
  XlsxWorksheetColumnPropertiesEdit, XlsxWorksheetFormatPropertiesEdit, XlsxWorksheetRowPropertiesEdit,
} from './spreadsheetTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { ensureExtensionNamespace } from './layoutAttributes.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, cloneOoxmlNode, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { MAX_XLSX_COLUMN, MAX_XLSX_ROW } from './cellReference.js';
import { inspectXlsxPackage } from './package.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { requireSheetData, resolveXlsxRows, xlsxRowHasNoSemanticContent } from './worksheetGridXml.js';
const ADDITIONAL_CHARACTERISTICS_NAMESPACE = OOXML_NAMESPACE.spreadsheet2010AdditionalCharacteristics;
export const xlsxOutlineVisibilityNamespace = 'urn:mokrew:xlsx:outline-visibility:1';
export function applyXlsxWorksheetFormatPropertiesEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetFormatPropertiesEdit): readonly string[] {
    validateFormatEdit(edit);
    const target = worksheetTarget(entries, edit.sheetId);
    const model = parseXlsxWorksheetModel(entries, edit.sheetId);
    if (!hasDefinedEdit(edit, ['sheetId']))
        return Object.freeze([]);
    const { document, root } = worksheetDocument(entries, target.partPath, target.namespaceUri);
    const format = ensureSheetFormat(root, target.namespaceUri, model.format?.defaultRowHeight ?? 15);
    setNullableAttribute(format, 'baseColWidth', edit.baseColumnWidth);
    setNullableAttribute(format, 'defaultColWidth', edit.defaultColumnWidth);
    setNullableAttribute(format, 'defaultRowHeight', edit.defaultRowHeight);
    setNullableBoolean(format, 'customHeight', edit.customHeight);
    setNullableBoolean(format, 'zeroHeight', edit.zeroHeight);
    setNullableBoolean(format, 'thickTop', edit.thickTop);
    setNullableBoolean(format, 'thickBottom', edit.thickBottom);
    setNamespacedNumber(root, format, 'dyDescent', edit.dyDescent);
    return Object.freeze(writeXlsxPartTree(entries, target.partPath, document) ? [target.partPath] : []);
}
export function applyXlsxWorksheetColumnPropertiesEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetColumnPropertiesEdit): readonly string[] {
    return applyXlsxWorksheetColumnPropertiesEdits(entries, [edit]);
}
export function applyXlsxWorksheetColumnPropertiesEdits(entries: Map<string, Uint8Array>, edits: readonly XlsxWorksheetColumnPropertiesEdit[]) {
    if (!isList(edits) || edits.length === 0)
        throw new TypeError('XLSX column property edits must be a non-empty array');
    for (const edit of edits)
        validateColumnEdit(edit);
    const sheetId = itemAt(edits, 0).sheetId;
    if (edits.some((edit) => edit.sheetId !== sheetId))
        throw new Error('XLSX batched column property edits must target one worksheet');
    const target = worksheetTarget(entries, sheetId);
    const model = parseXlsxWorksheetModel(entries, sheetId);
    const { document, root } = worksheetDocument(entries, target.partPath, target.namespaceUri);
    ensureWorksheetChild(root, target.namespaceUri, 'cols');
    rewriteWorksheetColumns(root, target.namespaceUri, edits);
    updateOutlineCaches(root, target.namespaceUri, model.format?.defaultRowHeight ?? 15);
    return Object.freeze(writeXlsxPartTree(entries, target.partPath, document) ? [target.partPath] : []);
}
export function applyXlsxWorksheetRowPropertiesEdit(entries: Map<string, Uint8Array>, edit: XlsxWorksheetRowPropertiesEdit): readonly string[] {
    return applyXlsxWorksheetRowPropertiesEdits(entries, [edit]);
}
export function applyXlsxWorksheetRowPropertiesEdits(entries: Map<string, Uint8Array>, edits: readonly XlsxWorksheetRowPropertiesEdit[]) {
    if (!isList(edits) || edits.length === 0)
        throw new TypeError('XLSX row property edits must be a non-empty array');
    for (const edit of edits)
        validateRowEdit(edit);
    const sheetId = itemAt(edits, 0).sheetId;
    if (edits.some((edit) => edit.sheetId !== sheetId))
        throw new Error('XLSX batched row property edits must target one worksheet');
    const target = worksheetTarget(entries, sheetId);
    const model = parseXlsxWorksheetModel(entries, sheetId);
    const { document, root } = worksheetDocument(entries, target.partPath, target.namespaceUri);
    const sheetData = requireSheetData(root, target.namespaceUri);
    const originalRows = resolveXlsxRows(sheetData, target.namespaceUri);
    const rowsByIndex = new Map(originalRows.map(({ index, element }) => [index, element]));
    for (const edit of edits) {
        let row = rowsByIndex.get(edit.row);
        if (!row) {
            row = ooxmlElement(ooxmlName(sheetData.name.prefix, 'row', target.namespaceUri), [
                { name: ooxmlName('', 'r', ''), value: String(edit.row) },
            ]);
            rowsByIndex.set(edit.row, row);
        }
        setNullableAttribute(row, 's', edit.styleIndex);
        setNullableBoolean(row, 'customFormat', inferredCustomFlag(edit.customFormat, edit.styleIndex));
        setNullableAttribute(row, 'ht', edit.height);
        setNullableBoolean(row, 'hidden', edit.hidden);
        setOutlineManualHidden(root, row, edit);
        setNullableBoolean(row, 'customHeight', inferredCustomFlag(edit.customHeight, edit.height));
        setNullableAttribute(row, 'outlineLevel', edit.outlineLevel);
        setNullableBoolean(row, 'collapsed', edit.collapsed);
        setNullableBoolean(row, 'thickTop', edit.thickTop);
        setNullableBoolean(row, 'thickBot', edit.thickBottom);
        setNullableBoolean(row, 'ph', edit.phonetic);
        setNamespacedNumber(root, row, 'dyDescent', edit.dyDescent, sheetData);
        if (xlsxRowHasNoSemanticContent(row)) rowsByIndex.delete(edit.row);
    }
    updateRowChildren(sheetData, originalRows, rowsByIndex, target.namespaceUri);
    updateOutlineCaches(root, target.namespaceUri, model.format?.defaultRowHeight ?? 15);
    return Object.freeze(writeXlsxPartTree(entries, target.partPath, document) ? [target.partPath] : []);
}
export function validateFormatEdit(edit: XlsxWorksheetFormatPropertiesEdit): void {
    validateSheetId(edit.sheetId);
    validateNullableInteger('baseColumnWidth', edit.baseColumnWidth, 0, 255);
    validateNullableNumber('defaultColumnWidth', edit.defaultColumnWidth, 0, 65_535.999_999);
    validateOptionalNumber('defaultRowHeight', edit.defaultRowHeight, 0, 409.5);
    validateNullableBooleans(edit, ['customHeight', 'zeroHeight', 'thickTop', 'thickBottom']);
    validateNullableNumber('dyDescent', edit.dyDescent, -Number.MAX_VALUE, Number.MAX_VALUE);
}
export function validateColumnEdit(edit: XlsxWorksheetColumnPropertiesEdit): void {
    validateSheetId(edit.sheetId);
    validateInteger('column min', edit.min, 1, MAX_XLSX_COLUMN);
    validateInteger('column max', edit.max, 1, MAX_XLSX_COLUMN);
    if (edit.min > edit.max)
        throw new TypeError(`XLSX column range is reversed: ${edit.min}:${edit.max}`);
    validateNullableNumber('column width', edit.width, 0, 255);
    validateNullableInteger('column styleIndex', edit.styleIndex, 0, 65_429);
    validateNullableInteger('column outlineLevel', edit.outlineLevel, 0, 7);
    validateNullableBooleans(edit, ['hidden', 'bestFit', 'customWidth', 'phonetic', 'collapsed']);
}
export function validateRowEdit(edit: XlsxWorksheetRowPropertiesEdit): void {
    validateSheetId(edit.sheetId);
    validateInteger('row', edit.row, 1, MAX_XLSX_ROW);
    validateNullableInteger('row styleIndex', edit.styleIndex, 0, 65_490);
    validateNullableNumber('row height', edit.height, 0, 409.5);
    validateNullableInteger('row outlineLevel', edit.outlineLevel, 0, 7);
    validateNullableNumber('row dyDescent', edit.dyDescent, -Number.MAX_VALUE, Number.MAX_VALUE);
    validateNullableBooleans(edit, [
        'customFormat', 'hidden', 'customHeight', 'collapsed', 'thickTop', 'thickBottom', 'phonetic',
    ]);
}
function applyColumnAttributes(root: OoxmlXmlElement, column: OoxmlXmlElement, edit: XlsxWorksheetColumnPropertiesEdit): void {
    setNullableAttribute(column, 'width', edit.width);
    setNullableAttribute(column, 'style', edit.styleIndex);
    setNullableBoolean(column, 'hidden', edit.hidden);
    setOutlineManualHidden(root, column, edit);
    setNullableBoolean(column, 'bestFit', edit.bestFit);
    setNullableBoolean(column, 'customWidth', inferredCustomFlag(edit.customWidth, edit.width));
    setNullableBoolean(column, 'phonetic', edit.phonetic);
    setNullableAttribute(column, 'outlineLevel', edit.outlineLevel);
    setNullableBoolean(column, 'collapsed', edit.collapsed);
}
// Both schemas allow multiple cols sections. Keep the owning section
// (including local namespaces and extension metadata) when splitting runs.
export function rewriteWorksheetColumns(root: OoxmlXmlElement, ns: string, edits: readonly XlsxWorksheetColumnPropertiesEdit[], coordinate:(index:number)=>number|undefined = index=>index) {
    const sections = childOoxmlElements(root, ns, 'cols');
    const firstSection = sections[0];
    if (!firstSection) return;
    const output = new Map<OoxmlXmlElement, OoxmlXmlElement[]>(sections.map(group => [group, []]));
    const effective = new Array<{group:OoxmlXmlElement;column:OoxmlXmlElement} | undefined>(MAX_XLSX_COLUMN + 1);
    for (const group of sections) {
        for (const column of childOoxmlElements(group, ns, 'col')) {
            const min = Number(getOoxmlAttribute(column, undefined, 'min'));
            const max = Number(getOoxmlAttribute(column, undefined, 'max'));
            if (!Number.isInteger(min) || !Number.isInteger(max) || min < 1 || min > max || max > MAX_XLSX_COLUMN)
                throw new Error(`XLSX column range is invalid: ${min}:${max}`);
            const slot = { group, column };
            for (let i = min; i <= max; ++i) {
                const next = coordinate(i);
                if (next !== undefined) effective[next] = slot;
            }
        }
    }
    // Assign gaps to the preceding section before applying edits in any order.
    const owners = new Array<OoxmlXmlElement>(MAX_XLSX_COLUMN + 1);
    let owner = firstSection;
    for (let i = 1; i <= MAX_XLSX_COLUMN; ++i) {
        owner = effective[i]?.group ?? owner;
        owners[i] = owner;
    }
    for (const edit of edits) {
        for (let i = edit.min; i <= edit.max; i++) {
            const group = owners[i] ?? firstSection;
            const current = effective[i];
            const column = current ? cloneOoxmlNode(current.column)
                : ooxmlElement(ooxmlName(group.name.prefix, 'col', ns));
            applyColumnAttributes(root, column, edit);
            effective[i] = {group, column};
        }
    }
    for (let index = 1; index <= MAX_XLSX_COLUMN; ) {
        const slot = effective[index];
        if (!slot || (edits.length && !columnHasEffect(slot.column))) {
            index++;
            continue;
        }
        const signature = columnSignature(slot.column);
        let max = index;
        while (max < MAX_XLSX_COLUMN) {
            const next = effective[max+1];
            if (next?.group !== slot.group || columnSignature(next.column) !== signature) break;
            max++;
        }
        const column = cloneOoxmlNode(slot.column);
        setOoxmlAttribute(column, ooxmlName('', 'min', ''), String(index));
        setOoxmlAttribute(column, ooxmlName('', 'max', ''), String(max));
        output.get(slot.group)?.push(column);
        index = max + 1;
    }
    for (const [section, columns] of output) {
        replaceColumnChildren(section, ns, columns);
        if (!columns.length && !childOoxmlElements(section).length)
            root.children.splice(root.children.indexOf(section), 1);
    }
}
function columnSignature(element: OoxmlXmlElement): string {
    return JSON.stringify(element.attributes
        .filter(({ name }) => name.namespaceUri || name.localName !== 'min' && name.localName !== 'max')
        .map(({ name, value }) => [name.namespaceUri, name.localName, value])
        .sort((left, right) => JSON.stringify(left).localeCompare(JSON.stringify(right))));
}
function columnHasEffect(element: OoxmlXmlElement): boolean {
    return element.attributes.some(({ name, value }) => {
        if (name.namespaceUri) return name.namespaceUri !== OOXML_NAMESPACE.xmlns;
        if (name.localName === 'min' || name.localName === 'max')
            return false;
        if (['hidden', 'bestFit', 'customWidth', 'phonetic', 'collapsed'].includes(name.localName))
            return isTrue(value);
        if (name.localName === 'outlineLevel' || name.localName === 'style')
            return Number(value) !== 0;
        return true;
    });
}
function replaceColumnChildren(columns: OoxmlXmlElement, namespaceUri: string, normalized: readonly OoxmlXmlElement[]): void {
    const first = columns.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'col');
    columns.children = columns.children.filter((node) => !(node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && node.name.localName === 'col'));
    columns.children.splice(first >= 0 ? Math.min(first, columns.children.length) : 0, 0, ...normalized);
}
function updateRowChildren(sheetData: OoxmlXmlElement, original: ReturnType<typeof resolveXlsxRows>, rowsByIndex: Map<number, OoxmlXmlElement>, namespaceUri: string) {
    const existing = new Set(original.map(({ index }) => index));
    const indexByElement = new Map(original.map(({ index, element }) => [element, index]));
    const inserted = [...rowsByIndex.keys()].filter(index => !existing.has(index)).sort((left, right) => left - right);
    let insertedIndex = 0;
    let previous = 0;
    let scanned = 0;
    const lastOriginal = original.at(-1)?.index ?? 0;
    const children: OoxmlXmlElement['children'][number][] = [];
    function append(index: number | null) {
        if (index===null) return;
        const row = rowsByIndex.get(index);
        if (!row) return;
        if (getOoxmlAttribute(row, undefined, 'r') === undefined && index !== previous + 1)
            setOoxmlAttribute(row, ooxmlName('', 'r', ''), String(index));
        children.push(row);
        previous = index;
    }
    for (const child of sheetData.children) {
        const index = child.kind === 'element' ? indexByElement.get(child) : undefined;
        if (index !== undefined) {
            while (insertedIndex < inserted.length && itemAt(inserted, insertedIndex) < index) append(itemAt(inserted, insertedIndex++));
            append(index);
            scanned = index;
        } else {
            if (child.kind === 'element' && child.name.namespaceUri === namespaceUri
                && scanned === lastOriginal) {
                while (insertedIndex < inserted.length) append(itemAt(inserted, insertedIndex++));
            }
            children.push(child);
        }
    }
    while (insertedIndex < inserted.length) append(itemAt(inserted, insertedIndex++));
    sheetData.children = children;
}
function updateOutlineCaches(root: OoxmlXmlElement, namespaceUri: string, fallbackRowHeight: number): void {
    const format = ensureSheetFormat(root, namespaceUri, fallbackRowHeight);
    const sheetData = requireSheetData(root, namespaceUri);
    let columnLevel = 0;
    for (const group of childOoxmlElements(root, namespaceUri, 'cols')) {
        for (const col of childOoxmlElements(group, namespaceUri, 'col'))
            columnLevel = Math.max(columnLevel, Number(getOoxmlAttribute(col, undefined, 'outlineLevel') ?? 0));
    }
    const rowLevel = childOoxmlElements(sheetData, namespaceUri, 'row').reduce((level, row) =>
        Math.max(level, Number(getOoxmlAttribute(row, undefined, 'outlineLevel') ?? 0)), 0);
    setOoxmlAttribute(format, ooxmlName('', 'outlineLevelCol', ''), columnLevel === 0 ? undefined : String(columnLevel));
    setOoxmlAttribute(format, ooxmlName('', 'outlineLevelRow', ''), rowLevel === 0 ? undefined : String(rowLevel));
}
function worksheetTarget(entries: Map<string, Uint8Array>, sheetId: string) {
    const inspection = inspectXlsxPackage(entries);
    const sheet = parseXlsxWorkbookModel(entries).sheets.find(({ id }: { id: string }) => id === sheetId);
    if (!sheet)
        throw new Error(`XLSX worksheet was not found: ${sheetId}`);
    if (sheet.kind !== 'worksheet')
        throw new Error(`XLSX ${sheet.kind} does not expose row or column dimensions: ${sheet.name}`);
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
function ensureSheetFormat(root: OoxmlXmlElement, namespaceUri: string, defaultRowHeight: number): OoxmlXmlElement {
    const element = ensureWorksheetChild(root, namespaceUri, 'sheetFormatPr');
    if (getOoxmlAttribute(element, undefined, 'defaultRowHeight') === undefined) {
        setOoxmlAttribute(element, ooxmlName('', 'defaultRowHeight', ''), String(defaultRowHeight));
    }
    return element;
}
function ensureWorksheetChild(root: OoxmlXmlElement, namespaceUri: string, localName: 'sheetFormatPr' | 'cols'): OoxmlXmlElement {
    const existing = firstOoxmlElement(root, namespaceUri, localName);
    if (existing)
        return existing;
    const element = ooxmlElement(ooxmlName(root.name.prefix, localName, namespaceUri));
    const order = requireWorksheetChildOrder(localName);
    const insertion = root.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri
        && (xlsxWorksheetChildOrder(node.name.localName) ?? Number.MAX_SAFE_INTEGER) > order);
    root.children.splice(insertion >= 0 ? insertion : root.children.length, 0, element);
    return element;
}
function setNamespacedNumber(root: OoxmlXmlElement, element: OoxmlXmlElement, localName: string, value: number | null | undefined, parent?: OoxmlXmlElement): void {
    if (value === undefined)
        return;
    const existing = element.attributes.find(({ name }) => name.namespaceUri === ADDITIONAL_CHARACTERISTICS_NAMESPACE && name.localName === localName);
    if (value === null) {
        if (existing)
            element.attributes.splice(element.attributes.indexOf(existing), 1);
        return;
    }
    const prefix = existing?.name.prefix ?? ensureExtensionNamespace(root, ADDITIONAL_CHARACTERISTICS_NAMESPACE,
        'x14ac', (parent ? [parent, element] : [element]));
    setOoxmlAttribute(element, ooxmlName(prefix, localName, ADDITIONAL_CHARACTERISTICS_NAMESPACE), String(value));
}
function setOutlineManualHidden(root: OoxmlXmlElement, dimension: OoxmlXmlElement, edit: XlsxWorksheetColumnPropertiesEdit | XlsxWorksheetRowPropertiesEdit) {
    const explicit = edit.outlineManualHidden ?? (edit.hidden === false ? false : undefined);
    if (explicit === undefined)
        return;
    const existing = dimension.attributes.find(({ name }) => name.namespaceUri === xlsxOutlineVisibilityNamespace && name.localName === 'manualHidden');
    if (!explicit) {
        if (existing)
            dimension.attributes.splice(dimension.attributes.indexOf(existing), 1);
        return;
    }
    const prefix = existing?.name.prefix ?? ensureExtensionNamespace(root, xlsxOutlineVisibilityNamespace, 'mkOutline');
    setOoxmlAttribute(dimension, ooxmlName(prefix, 'manualHidden', xlsxOutlineVisibilityNamespace), '1');
}
function setNullableAttribute(element: OoxmlXmlElement, name: string, value: string | number | null | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : String(value));
}
function setNullableBoolean(element: OoxmlXmlElement, name: string, value: boolean | null | undefined): void {
    if (value === undefined)
        return;
    setOoxmlAttribute(element, ooxmlName('', name, ''), value === null ? undefined : value ? '1' : '0');
}
function inferredCustomFlag(explicit: boolean | null | undefined, source: number | null | undefined): boolean | null | undefined {
    if (explicit !== undefined)
        return explicit;
    if (source === undefined)
        return undefined;
    return source === null ? null : true;
}
function validateSheetId(value: string): void {
    if (!value)
        throw new TypeError('XLSX worksheet sheetId must not be empty');
}
function validateInteger(name: string, value: number, minimum: number, maximum: number): void {
    if (!Number.isSafeInteger(value) || value < minimum || value > maximum) {
        throw new TypeError(`XLSX ${name} must be an integer between ${minimum} and ${maximum}`);
    }
}
function validateNullableInteger(name: string, value: number | null | undefined, minimum: number, maximum: number): void {
    if (value !== undefined && value !== null)
        validateInteger(name, value, minimum, maximum);
}
function validateOptionalNumber(name: string, value: number | undefined, minimum: number, maximum: number): void {
    if (value !== undefined && (!Number.isFinite(value) || value < minimum || value > maximum)) {
        throw new TypeError(`XLSX ${name} must be between ${minimum} and ${maximum}`);
    }
}
function validateNullableNumber(name: string, value: number | null | undefined, minimum: number, maximum: number): void {
    if (value !== undefined && value !== null && (!Number.isFinite(value) || value < minimum || value > maximum)) {
        throw new TypeError(`XLSX ${name} must be between ${minimum} and ${maximum}`);
    }
}
function validateNullableBooleans(edit: object, names: readonly string[]): void {
    const record = edit;
    for (const name of names) {
        const value = record[name as keyof typeof record];
        if (value !== undefined && value !== null && typeof value !== 'boolean') {
            throw new TypeError(`XLSX ${name} must be a boolean or null`);
        }
    }
}
function hasDefinedEdit(edit: XlsxWorksheetFormatPropertiesEdit, ignored: readonly string[]): boolean {
    return Object.entries({...edit}).some(([key, value]) => !ignored.includes(key) && value !== undefined);
}
function isTrue(value: string): boolean {
    return value === '1' || value === 'true' || value === 'on';
}
