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
  XlsxCellFormulaModel, XlsxDynamicArrayMetadataModel, XlsxFormulaEdit, XlsxFormulaResolution,
  XlsxInactiveFormulaAttributes, XlsxSharedFormulaMasterModel,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement, XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, } from '@mokrew/document/opc/ooxml/xmlAst';
import { parseXlsxCellRangeReference, parseXlsxCellReference, } from './cellReference.js';
import { xlsxStoredFormulaText } from './formulaLanguage.js';
import { readXlsxXmlSpace } from './xmlSpace.js';
const FORMULA_ATTRIBUTES = new Set([
    'aca', 'bx', 'ca', 'del1', 'del2', 'dt2D', 'dtr', 'r1', 'r2', 'ref', 'si', 't',
]);
const MAX_FORMULA_CHARACTERS = 8_192;
export function readXlsxFormulaSpace(element: OoxmlXmlElement) {
    return readXlsxXmlSpace(element, 'formula');
}
export function parseXlsxCellFormula(element: OoxmlXmlElement, cellReference: string, dynamicMetadata: XlsxDynamicArrayMetadataModel | undefined): XlsxCellFormulaModel {
    if (childOoxmlElements(element).length > 0)
        throw new Error('XLSX cell formula must contain text only');
    for (const attribute of element.attributes) {
        if (attribute.name.namespaceUri === OOXML_NAMESPACE.xml && attribute.name.localName === 'space')
            continue;
        if (attribute.name.namespaceUri === OOXML_NAMESPACE.xmlns)
            continue;
        if (attribute.name.namespaceUri || !FORMULA_ATTRIBUTES.has(attribute.name.localName)) {
            throw new Error(`Unsupported XLSX formula attribute: ${attribute.name.qualifiedName}`);
        }
    }
    const rawSpace = readXlsxFormulaSpace(element);
    const text = element.children
        .map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '')
        .join('');
    if (text.length > MAX_FORMULA_CHARACTERS)
        throw new RangeError(`XLSX formula exceeds ${MAX_FORMULA_CHARACTERS} characters`);
    const type = getOoxmlAttribute(element, undefined, 't') ?? 'normal';
    if (type !== 'normal' && type !== 'shared' && type !== 'array' && type !== 'dataTable') {
        throw new Error(`XLSX formula type is invalid: ${type}`);
    }
    const common = Object.freeze({
        text,
        preserveSpace: rawSpace === 'preserve',
        calculateCell: booleanAttribute(element, 'ca', false),
        assignsValueToName: booleanAttribute(element, 'bx', false),
    });
    const reference = optionalRange(element, 'ref');
    const sharedIndex = optionalUnsignedAttribute(element, 'si');
    const alwaysCalculateArray = optionalBooleanAttribute(element, 'aca');
    const twoDimensional = optionalBooleanAttribute(element, 'dt2D');
    const rowInput = optionalBooleanAttribute(element, 'dtr');
    const input1Deleted = optionalBooleanAttribute(element, 'del1');
    const input2Deleted = optionalBooleanAttribute(element, 'del2');
    const inputCell1 = optionalCell(element, 'r1');
    const inputCell2 = optionalCell(element, 'r2');
    if (type === 'normal') {
        requireFormulaText(text, 'normal');
        if (dynamicMetadata)
            throw new Error(`XLSX dynamic-array metadata on ${cellReference} requires an array formula`);
        return Object.freeze({
            kind: 'normal', ...common,
            ...inactiveFormulaAttributes({
                range: reference, sharedIndex, alwaysCalculateArray, twoDimensional, rowInput,
                input1Deleted, input2Deleted, inputCell1, inputCell2,
            }),
        });
    }
    if (type === 'shared') {
        if (sharedIndex === undefined)
            throw new Error('XLSX shared formula si is required');
        if (dynamicMetadata)
            throw new Error(`XLSX dynamic-array metadata on ${cellReference} requires an array formula`);
        const inactive = inactiveFormulaAttributes({
            alwaysCalculateArray, twoDimensional, rowInput,
            input1Deleted, input2Deleted, inputCell1, inputCell2,
        });
        if (reference) {
            requireFormulaText(text, 'shared master');
            assertRangeContains(reference, cellReference, 'shared formula');
            return Object.freeze({ kind: 'shared', role: 'master', sharedIndex, range: reference, ...common, ...inactive });
        }
        return Object.freeze({ kind: 'shared', role: 'follower', sharedIndex, ...common, ...inactive });
    }
    if (type === 'array') {
        if (!reference)
            throw new Error('XLSX array formula ref is required');
        requireFormulaText(text, 'array');
        assertRangeContains(reference, cellReference, 'array formula');
        const inactive = inactiveFormulaAttributes({
            sharedIndex, twoDimensional, rowInput,
            input1Deleted, input2Deleted, inputCell1, inputCell2,
        });
        if (dynamicMetadata) {
            return Object.freeze({
                kind: 'dynamicArray', range: reference,
                alwaysCalculateArray: alwaysCalculateArray ?? false,
                dynamicMetadata, ...common, ...inactive,
            });
        }
        return Object.freeze({
            kind: 'array', range: reference,
            alwaysCalculateArray: alwaysCalculateArray ?? false,
            ...common, ...inactive,
        });
    }
    if (!reference)
        throw new Error('XLSX data-table formula ref is required');
    assertRangeContains(reference, cellReference, 'data-table formula');
    const isTwoDimensional = twoDimensional ?? false;
    // P1 §18.3.1.40 gives dtr meaning only for a one-variable table.
    // External sometimes emits dt2D=1 and dtr=1 together. Keep the authored
    // direction as inactive metadata without changing the two input axes.
    const isRowInput = !isTwoDimensional && (rowInput ?? false);
    const isInput1Deleted = input1Deleted ?? false;
    const isInput2Deleted = input2Deleted ?? false;
    if (!inputCell1 && !isInput1Deleted)
        throw new Error('XLSX data-table formula r1 is required unless del1 is true');
    if (isTwoDimensional) {
        if (!inputCell2 && !isInput2Deleted)
            throw new Error('XLSX two-dimensional data-table formula r2 is required unless del2 is true');
    }
    else if (inputCell2 || isInput2Deleted) {
        throw new Error('XLSX one-dimensional data-table formula must not specify r2 or del2');
    }
    if (dynamicMetadata)
        throw new Error(`XLSX dynamic-array metadata on ${cellReference} requires an array formula`);
    return Object.freeze({
        kind: 'dataTable', range: reference,
        twoDimensional: isTwoDimensional,
        rowInput: isRowInput,
        ...(inputCell1 ? { inputCell1 } : {}),
        ...(inputCell2 ? { inputCell2 } : {}),
        input1Deleted: isInput1Deleted,
        input2Deleted: isInput2Deleted,
        ...common,
        ...inactiveFormulaAttributes({ sharedIndex, alwaysCalculateArray, rowInput: isTwoDimensional ? rowInput : undefined }),
    });
}
export function validateXlsxFormulaEdit(edit: XlsxFormulaEdit, cellReference: string): void {
    if (!edit || typeof edit !== 'object')
        throw new TypeError('XLSX formula edit must be an object');
    parseXlsxCellReference(cellReference);
    for (const [name, value] of [
        ['preserveSpace', edit.preserveSpace],
        ['calculateCell', edit.calculateCell],
        ['assignsValueToName', edit.assignsValueToName],
    ]) {
        if (value !== undefined && typeof value !== 'boolean')
            throw new TypeError(`XLSX formula ${name} must be a boolean`);
    }
    if (edit.kind === 'normal') {
        validateEditText(edit.text, 'normal');
        return;
    }
    if (edit.kind === 'shared') {
        validateEditText(edit.text, 'shared');
        unsignedEdit(edit.sharedIndex, 'shared formula index');
        const range = parseXlsxCellRangeReference(edit.range);
        assertRangeContains(range, cellReference, 'shared formula');
        return;
    }
    if (edit.kind === 'array' || edit.kind === 'dynamicArray') {
        validateEditText(edit.text, edit.kind);
        const range = parseXlsxCellRangeReference(edit.range);
        if (range.startCell !== cellReference)
            throw new Error(`XLSX ${edit.kind} master must be the top-left cell of ${range.reference}`);
        if (edit.alwaysCalculateArray !== undefined && typeof edit.alwaysCalculateArray !== 'boolean') {
            throw new TypeError('XLSX formula alwaysCalculateArray must be a boolean');
        }
        return;
    }
    if (edit.kind === 'dataTable') {
        if (edit.text !== undefined && typeof edit.text !== 'string')
            throw new TypeError('XLSX data-table formula text must be a string');
        if ((edit.text?.length ?? 0) > MAX_FORMULA_CHARACTERS)
            throw new RangeError(`XLSX formula exceeds ${MAX_FORMULA_CHARACTERS} characters`);
        const range = parseXlsxCellRangeReference(edit.range);
        if (range.startCell !== cellReference)
            throw new Error(`XLSX dataTable master must be the top-left cell of ${range.reference}`);
        for (const [name, value] of [
            ['twoDimensional', edit.twoDimensional], ['rowInput', edit.rowInput],
            ['input1Deleted', edit.input1Deleted], ['input2Deleted', edit.input2Deleted],
        ]) {
            if (value !== undefined && typeof value !== 'boolean')
                throw new TypeError(`XLSX data-table ${name} must be a boolean`);
        }
        const inputCell1 = edit.inputCell1 === undefined ? undefined : canonicalReference(edit.inputCell1);
        const inputCell2 = edit.inputCell2 === undefined ? undefined : canonicalReference(edit.inputCell2);
        const input1Deleted = edit.input1Deleted ?? false;
        const input2Deleted = edit.input2Deleted ?? false;
        const twoDimensional = edit.twoDimensional ?? false;
        if (!inputCell1 && !input1Deleted)
            throw new Error('XLSX data-table inputCell1 is required unless input1Deleted is true');
        if (twoDimensional) {
            if (!inputCell2 && !input2Deleted)
                throw new Error('XLSX two-dimensional data-table inputCell2 is required unless input2Deleted is true');
            if (edit.rowInput === true)
                throw new Error('XLSX data-table rowInput applies only to one-dimensional tables');
        }
        else if (inputCell2 || input2Deleted) {
            throw new Error('XLSX one-dimensional data-table must not specify inputCell2 or input2Deleted');
        }
        return;
    }
    throw new TypeError(`XLSX formula edit kind is invalid: ${(edit as {kind: string}).kind}`);
}
export function createXlsxCellFormulaElement(prefix: string, namespaceUri: string, cellReference: string, edit: XlsxFormulaEdit): OoxmlXmlElement {
    validateXlsxFormulaEdit(edit, cellReference);
    const attributes: { name: import('@mokrew/document/opc/ooxml/index').OoxmlQualifiedName; value: string; }[] = [];
    if (edit.kind !== 'normal') {
        attributes.push({ name: ooxmlName('', 't', ''), value: edit.kind === 'dynamicArray' ? 'array' : edit.kind });
    }
    if (edit.kind !== 'normal') {
        attributes.push({ name: ooxmlName('', 'ref', ''), value: parseXlsxCellRangeReference(edit.range).reference });
    }
    if (edit.kind === 'shared')
        attributes.push({ name: ooxmlName('', 'si', ''), value: String(edit.sharedIndex) });
    if ((edit.kind === 'array' || edit.kind === 'dynamicArray') && edit.alwaysCalculateArray !== undefined) {
        attributes.push({ name: ooxmlName('', 'aca', ''), value: edit.alwaysCalculateArray ? '1' : '0' });
    }
    if (edit.kind === 'dataTable') {
        if (edit.twoDimensional !== undefined)
            attributes.push({ name: ooxmlName('', 'dt2D', ''), value: edit.twoDimensional ? '1' : '0' });
        if (edit.rowInput !== undefined)
            attributes.push({ name: ooxmlName('', 'dtr', ''), value: edit.rowInput ? '1' : '0' });
        if (edit.inputCell1 !== undefined)
            attributes.push({ name: ooxmlName('', 'r1', ''), value: canonicalReference(edit.inputCell1) });
        if (edit.inputCell2 !== undefined)
            attributes.push({ name: ooxmlName('', 'r2', ''), value: canonicalReference(edit.inputCell2) });
        if (edit.input1Deleted !== undefined)
            attributes.push({ name: ooxmlName('', 'del1', ''), value: edit.input1Deleted ? '1' : '0' });
        if (edit.input2Deleted !== undefined)
            attributes.push({ name: ooxmlName('', 'del2', ''), value: edit.input2Deleted ? '1' : '0' });
    }
    if (edit.calculateCell !== undefined)
        attributes.push({ name: ooxmlName('', 'ca', ''), value: edit.calculateCell ? '1' : '0' });
    if (edit.assignsValueToName !== undefined)
        attributes.push({ name: ooxmlName('', 'bx', ''), value: edit.assignsValueToName ? '1' : '0' });
    const text = xlsxStoredFormulaText(edit.text ?? '');
    if (edit.preserveSpace === true || /^\s|\s$/u.test(text)) {
        attributes.push({ name: ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), value: 'preserve' });
    }
    return ooxmlElement(ooxmlName(prefix, 'f', namespaceUri), attributes, text ? [{ kind: 'text', value: text }] : []);
}
export function resolveXlsxFormulaGroups(cells: readonly Readonly<{ reference: string; row: number; column: number; formula?: XlsxCellFormulaModel }>[]): ReadonlyMap<string, XlsxFormulaResolution> {
    const result = new Map<string, XlsxFormulaResolution>();
    const sharedMasters = new Map<number, Readonly<{ reference: string; formula: XlsxSharedFormulaMasterModel }>>();
    const groupRanges: Array<Readonly<{
    kind: 'shared' | 'array' | 'dataTable' | 'dynamicArray';
    masterCell: string;
    range: XlsxCellRangeReference;
  }>> = [];
    for (const cell of cells) {
        const formula = cell.formula;
        if (!formula)
            continue;
        result.set(cell.reference, Object.freeze({ formula }));
        if (formula.kind === 'shared' && formula.role === 'master') {
            if (sharedMasters.has(formula.sharedIndex))
                throw new Error(`Duplicate XLSX shared formula master si: ${formula.sharedIndex}`);
            sharedMasters.set(formula.sharedIndex, Object.freeze({ reference: cell.reference, formula }));
            groupRanges.push(Object.freeze({ kind: 'shared', masterCell: cell.reference, range: formula.range }));
        }
        else if (formula.kind === 'array' || formula.kind === 'dataTable' || formula.kind === 'dynamicArray') {
            if (formula.range.startCell !== cell.reference) {
                throw new Error(`XLSX ${formula.kind} master must be the top-left cell of ${formula.range.reference}`);
            }
            groupRanges.push(Object.freeze({ kind: formula.kind, masterCell: cell.reference, range: formula.range }));
        }
    }
    for (let left = 0; left < groupRanges.length; left += 1) {
        for (let right = left + 1; right < groupRanges.length; right += 1) {
            if (rangesOverlap(itemAt(groupRanges, left).range, itemAt(groupRanges, right).range)) {
                throw new Error(`Overlapping XLSX formula ranges: ${itemAt(groupRanges, left).range.reference} and ${itemAt(groupRanges, right).range.reference}`);
            }
        }
    }
    for (const cell of cells) {
        const formula = cell.formula;
        if (formula?.kind === 'shared' && formula.role === 'follower') {
            const master = sharedMasters.get(formula.sharedIndex);
            if (!master)
                throw new Error(`XLSX shared formula master is missing for si ${formula.sharedIndex}`);
            if (!rangeContains(master.formula.range, cell.row, cell.column)) {
                throw new Error(`XLSX shared formula follower ${cell.reference} is outside ${master.formula.range.reference}`);
            }
            result.set(cell.reference, Object.freeze({
                formula: Object.freeze({
                    ...formula,
                    masterCell: master.reference,
                    range: master.formula.range,
                    masterText: master.formula.text,
                }),
            }));
        }
    }
    for (const group of groupRanges) {
        if (group.kind === 'shared')
            continue;
        for (const cell of cells) {
            if (cell.reference === group.masterCell || !rangeContains(group.range, cell.row, cell.column))
                continue;
            if (cell.formula)
                throw new Error(`XLSX ${group.kind} dependent cell ${cell.reference} must not contain a formula`);
            result.set(cell.reference, Object.freeze({
                membership: Object.freeze({ kind: group.kind, masterCell: group.masterCell, range: group.range.reference }),
            }));
        }
    }
    return result;
}
function requireFormulaText(text: string, label: string): void {
    if (!text)
        throw new Error(`XLSX ${label} formula text must not be empty`);
}
function validateEditText(text: string, label: string): void {
    if (typeof text !== 'string' || !text)
        throw new TypeError(`XLSX ${label} formula text must be a non-empty string`);
    if (text.length > MAX_FORMULA_CHARACTERS)
        throw new RangeError(`XLSX formula exceeds ${MAX_FORMULA_CHARACTERS} characters`);
}
function unsignedEdit(value: number, label: string): number {
    if (!Number.isSafeInteger(value) || value < 0 || value > 0xFFFF_FFFF) {
        throw new RangeError(`XLSX ${label} must be an unsigned 32-bit integer: ${value}`);
    }
    return value;
}
function assertRangeContains(range: XlsxCellRangeReference, cell: string, label: string): void {
    const reference = parseXlsxCellReference(cell);
    if (!rangeContains(range, reference.row, reference.column)) {
        throw new Error(`XLSX ${label} master ${cell} is outside ${range.reference}`);
    }
}
function rangeContains(range: XlsxCellRangeReference, row: number, column: number): boolean {
    return row >= range.start.row && row <= range.end.row
        && column >= range.start.column && column <= range.end.column;
}
function rangesOverlap(left: XlsxCellRangeReference, right: XlsxCellRangeReference): boolean {
    return left.start.row <= right.end.row && right.start.row <= left.end.row
        && left.start.column <= right.end.column && right.start.column <= left.end.column;
}
function inactiveFormulaAttributes(values: Readonly<{
    range?: XlsxCellRangeReference;
    sharedIndex?: number;
    alwaysCalculateArray?: boolean;
    twoDimensional?: boolean;
    rowInput?: boolean;
    inputCell1?: string;
    inputCell2?: string;
    input1Deleted?: boolean;
    input2Deleted?: boolean;
  }>): Readonly<{ inactiveAttributes?: XlsxInactiveFormulaAttributes }> {
    const inactive = Object.fromEntries(Object.entries(values).filter(([, value]) => value !== undefined));
    return Object.keys(inactive).length === 0
        ? Object.freeze({})
        : Object.freeze({ inactiveAttributes: Object.freeze(inactive) });
}
function optionalRange(element: OoxmlXmlElement, name: string): XlsxCellRangeReference | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    return raw === undefined ? undefined : parseXlsxCellRangeReference(raw);
}
function optionalCell(element: OoxmlXmlElement, name: string): string | undefined {
    const raw = getOoxmlAttribute(element, undefined, name);
    if (raw === undefined)
        return undefined;
    const parsed = parseXlsxCellReference(raw);
    return canonicalCell(parsed.column, parsed.row);
}
function canonicalCell(column: number, row: number): string {
    let value = column;
    let letters = '';
    while (value > 0) {
        letters = String.fromCharCode(65 + ((value - 1) % 26)) + letters;
        value = Math.floor((value - 1) / 26);
    }
    return `${letters}${row}`;
}
function canonicalReference(value: string): string {
    if (typeof value !== 'string')
        throw new TypeError('XLSX formula cell reference must be a string');
    const parsed = parseXlsxCellReference(value);
    return canonicalCell(parsed.column, parsed.row);
}
function booleanAttribute(element: OoxmlXmlElement, name: string, defaultValue: boolean): boolean {
    return optionalBooleanAttribute(element, name) ?? defaultValue;
}
function optionalBooleanAttribute(element: OoxmlXmlElement, name: string): boolean | undefined {
    const raw = getOoxmlAttribute(element, undefined, name)?.replace(/^[\t\n\r ]+|[\t\n\r ]+$/gu,'');
    if (raw === undefined)
        return undefined;
    if (raw === '1' || raw === 'true')
        return true;
    if (raw === '0' || raw === 'false')
        return false;
    throw new Error(`XLSX formula ${name} must be a boolean: ${raw}`);
}
function optionalUnsignedAttribute(element: OoxmlXmlElement, name: string): number | undefined {
    const raw = getOoxmlAttribute(element, undefined, name)?.replace(/^[\t\n\r ]+|[\t\n\r ]+$/gu,'');
    if (raw === undefined)
        return undefined;
    if (!/^(?:\+?\d+|-0+)$/u.test(raw))
        throw new Error(`XLSX formula ${name} must be an unsigned integer: ${raw}`);
    const value = Number(raw);
    if (!Number.isSafeInteger(value) || value > 0xFFFF_FFFF)
        throw new Error(`XLSX formula ${name} is out of range: ${raw}`);
    return value===0?0:value;
}
