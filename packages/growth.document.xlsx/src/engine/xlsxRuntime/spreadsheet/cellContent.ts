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
import type {
  ParsedXlsxCellContent, XlsxCellContentModel, XlsxCellErrorCode, XlsxCellStorageType, XlsxDateSystem,
  XlsxDynamicArrayMetadataModel, XlsxFormulaEdit, XlsxTypedCellContentEdit,
} from './spreadsheetTypes.js';
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { hasOpaqueValue, refuseOpaqueValue } from './opaqueCell.js';
import { parseXlsxNumberLiteral, serializeXlsxNumberLiteral } from '@mokrew/document/xlsx/formula-language';
import { encodeSpreadsheetText, decodeSpreadsheetText, validateSpreadsheetText } from './spreadsheetText.js';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { xlsxIsoDateSerial, xlsxDateTimeToSerial, xlsxDurationToSerial, xlsxTimeToSerial, } from './dateSerial.js';
import { createXlsxRichStringElement, parseXlsxRichString, validateXlsxRichStringEdit, } from './richText.js';
import { createXlsxCellFormulaElement, parseXlsxCellFormula, validateXlsxFormulaEdit, } from './formula.js';
export const XLSX_CELL_ERROR_CODES = Object.freeze([
    '#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA',
    '#SPILL!', '#CALC!', '#CONNECT!', '#BLOCKED!', '#UNKNOWN!', '#FIELD!', '#PYTHON!', '#BUSY!', '#TIMEOUT!',
]);
const CELL_CHILD_ORDER = new Map([['f', 0], ['v', 1], ['is', 2], ['extLst', 3]]);
export function parseXlsxCellContent(cell: OoxmlXmlElement, namespaceUri: string, sharedStringCount: number, stableInlineStringId: string, cellReference: string, dynamicMetadata: XlsxDynamicArrayMetadataModel | undefined, dateSystem: XlsxDateSystem): ParsedXlsxCellContent {
    const rawType = getOoxmlAttribute(cell, undefined, 't') ?? 'n';
    if (!isStorageType(rawType))
        throw new Error(`XLSX cell type is invalid: ${rawType}`);
    const children = childOoxmlElements(cell);
    let previousOrder = -1;
    const occurrences = new Map<string, number>();
    for (const child of children) {
        if (child.name.namespaceUri !== namespaceUri)
            continue;
        const order = CELL_CHILD_ORDER.get(child.name.localName);
        if (order === undefined)
            throw new Error(`Unsupported XLSX cell child: ${child.name.localName}`);
        if (order < previousOrder)
            throw new Error(`XLSX cell child order is invalid at ${child.name.localName}`);
        previousOrder = order;
        const occurrence = occurrences.get(child.name.localName) ?? 0;
        if (occurrence > 0)
            throw new Error(`Duplicate XLSX cell child: ${child.name.localName}`);
        occurrences.set(child.name.localName, occurrence + 1);
    }
    const formula = childOoxmlElements(cell, namespaceUri, 'f')[0];
    const value = childOoxmlElements(cell, namespaceUri, 'v')[0];
    const inline = childOoxmlElements(cell, namespaceUri, 'is')[0];
    if (rawType === 'inlineStr') {
        if (!inline || formula || value)
            throw new Error('XLSX inline string cell must contain only is, not f or v');
        return Object.freeze({
            storageType: rawType,
            content: Object.freeze({
                kind: 'inlineString',
                value: parseXlsxRichString(inline, namespaceUri, stableInlineStringId),
            }),
        });
    }
    if (inline)
        throw new Error(`XLSX ${rawType} cell must not contain inline string content`);
    const formulaModel = formula ? parseXlsxCellFormula(formula, cellReference, dynamicMetadata) : undefined;
    const lexical = value ? elementText(value) : undefined;
    if (rawType === 'str' && lexical !== undefined && !formulaModel) {
        // Some producers write literal text with t="str". Keep the raw cell unchanged until an edit.
        return Object.freeze({
            storageType: rawType,
            content: Object.freeze({ kind: 'inlineString', value: Object.freeze({ kind: 'plain', text: decodeSpreadsheetText(lexical) }) }),
        });
    }
    if (rawType === 's' && formula)
        throw new Error('XLSX shared string cell must not contain a formula');
    // Spreadsheet writers can emit an empty v placeholder for a formula that has not been calculated yet.
    // An empty cached string, by contrast, is an actual formula result.
    const noCache = formulaModel && rawType !== 'str' && lexical?.trim() === '';
    let content = lexical === undefined || noCache ? undefined : parseLexicalContent(rawType, lexical, sharedStringCount);
    if (content?.kind === 'number' && occurrences.has('extLst') && namespaceUri === OOXML_NAMESPACE.spreadsheetml) {
        const iso = originalIsoDate(cell, namespaceUri, content.value, dateSystem);
        if (iso) content = Object.freeze({kind:'date', iso});
    }
    return Object.freeze({
        storageType: rawType,
        ...(content ? { content } : {}),
        ...(formulaModel ? { formula: formulaModel } : {}),
    });
}
export function validateXlsxTypedCellContent(content: XlsxTypedCellContentEdit, formula: XlsxFormulaEdit | undefined, sharedStringCount: number, dateSystem: XlsxDateSystem, cellReference: string): void {
    if (!content || typeof content !== 'object')
        throw new TypeError('XLSX typed cell content must be an object');
    const { kind } = content;
    if (formula !== undefined)
        validateXlsxFormulaEdit(formula, cellReference);
    if (content.kind === 'blank')
        return;
    if (content.kind === 'number') {
        if (typeof content.value !== 'number' || !Number.isFinite(content.value))
            throw new TypeError('XLSX cell number must be finite');
        return;
    }
    if (content.kind === 'sharedString') {
        if (!Number.isSafeInteger(content.index) || content.index < 0 || content.index >= sharedStringCount) {
            throw new RangeError(`XLSX shared string index is outside 0:${Math.max(0, sharedStringCount - 1)}: ${content.index}`);
        }
        if (formula !== undefined)
            throw new TypeError('XLSX shared string cells cannot contain formulas');
        return;
    }
    if (content.kind === 'inlineString') {
        validateXlsxRichStringEdit(content.value);
        if (formula !== undefined)
            throw new TypeError('XLSX inline string cells cannot contain formulas');
        return;
    }
    if (content.kind === 'boolean') {
        if (typeof content.value !== 'boolean')
            throw new TypeError('XLSX cell boolean value must be a boolean');
        return;
    }
    if (content.kind === 'error') {
        if (!isErrorCode(content.code))
            throw new TypeError(`XLSX cell error code is invalid: ${content.code}`);
        return;
    }
    if (content.kind === 'formulaString') {
        if (typeof content.value !== 'string')
            throw new TypeError('XLSX formula string value must be a string');
        validateSpreadsheetText(content.value);
        if (!formula)
            throw new TypeError('XLSX formula string content requires a formula');
        return;
    }
    if (content.kind === 'date') {
        if (!isIso8601Date(content.iso))
            throw new TypeError(`XLSX cell date is not a valid ISO 8601 value: ${content.iso}`);
        return;
    }
    if (content.kind === 'serialDateTime') {
        xlsxDateTimeToSerial(content.value, dateSystem);
        return;
    }
    if (content.kind === 'time') {
        xlsxTimeToSerial(content.value);
        return;
    }
    if (content.kind === 'duration') {
        xlsxDurationToSerial(content.value);
        return;
    }
    throw new TypeError(`XLSX typed cell kind is invalid: ${kind}`);
}
// Date/time components and formatted runs are input forms. Calculators,
// agent reads and preview must observe the scalar that reopening would read.
// Scalar writes use identity to preserve the worksheet's original used range.
// Only rich text needs a new value with its runs joined for display.
function isPlainInline(content:Extract<XlsxTypedCellContentEdit,{kind:'inlineString'}>):
    content is {kind:'inlineString';value:Extract<import('./spreadsheetTypes.js').XlsxRichStringEdit,{kind:'plain'}>} {
    return content.value.kind==='plain';
}
export function canonicalXlsxCellContent(content: XlsxTypedCellContentEdit, dateSystem: XlsxDateSystem) {
    let value: number;
    switch (content.kind) {
        case 'serialDateTime': value = xlsxDateTimeToSerial(content.value, dateSystem); break;
        case 'time': value = xlsxTimeToSerial(content.value); break;
        case 'duration': value = xlsxDurationToSerial(content.value); break;
        case 'inlineString': {
            if (isPlainInline(content)) return content;
            if (content.value.kind !== 'rich') throw new TypeError('Invalid XLSX inline string');
            const text = content.value.runs.map((run) => run.text).join('');
            return Object.freeze({kind:'inlineString', value:Object.freeze({...content.value, text})});
        }
        default: return content;
    }
    return Object.freeze({kind:'number', value});
}
// Transitional ST_CellType has no "d". Consumers see an ordinary serial
// and number format. Keep the precise input (including offset) in a cell
// extension only while the authoritative serial still matches.
const DATE_NS = 'urn:mokrew:xlsx:iso-date:1';
function dateExtension(list: OoxmlXmlElement, ns: string) {
    return childOoxmlElements(list, ns, 'ext').find(ext => getOoxmlAttribute(ext, undefined, 'uri') === DATE_NS);
}
function originalIsoDate(cell: OoxmlXmlElement, ns: string, serial: number, dateSystem: XlsxDateSystem) {
    const list = childOoxmlElements(cell, ns, 'extLst')[0];
    const ext = list && dateExtension(list, ns);
    const node = ext && childOoxmlElements(ext, DATE_NS, 'date')[0];
    const iso = node && getOoxmlAttribute(node, undefined, 'iso');
    if (!isIso8601Date(iso)) return;
    try { if (iso!==undefined && xlsxIsoDateSerial(iso, dateSystem) === serial) return iso; }
    catch { /* Stale extension from a different date system. */ }
    return undefined;
}
function writeDateExtension(cell: OoxmlXmlElement, ns: string, iso: string | undefined) {
    let list = childOoxmlElements(cell, ns, 'extLst')[0];
    if (!list && !iso) return;
    if (!list) {
        list = ooxmlElement(ooxmlName(cell.name.prefix, 'extLst', ns));
        cell.children.push(list);
    }
    const previous = dateExtension(list, ns);
    if (previous) list.children = list.children.filter(node => node !== previous);
    if (iso) {
        const node = ooxmlElement(ooxmlName('mkd','date',DATE_NS));
        setOoxmlAttribute(node, ooxmlName('xmlns','mkd',OOXML_NAMESPACE.xmlns), DATE_NS);
        setOoxmlAttribute(node, ooxmlName('','iso',''), iso);
        const ext = ooxmlElement(ooxmlName(cell.name.prefix,'ext',ns), [], [node]);
        setOoxmlAttribute(ext, ooxmlName('','uri',''), DATE_NS);
        list.children.push(ext);
    } else if (previous && !list.children.length) cell.children = cell.children.filter(node => node !== list);
}
// During a namespace conversion leave formula attributes, cache ownership,
// unrelated extensions and the cell style intact.
export function convertXlsxIsoCell(cell: OoxmlXmlElement, dateSystem: XlsxDateSystem) {
    const ns = cell.name.namespaceUri;
    if (!['c','oc','nc'].includes(cell.name.localName)) return;
    const type = getOoxmlAttribute(cell, '', 't');
    if (ns === OOXML_NAMESPACE.strictSpreadsheetml) {
        // Only undo our lossless encoding when the saved serial still agrees.
        // A formatted number alone is not evidence of a physical ISO date.
        if (type !== undefined && type !== 'n') return;
        const value = childOoxmlElements(cell, ns, 'v')[0];
        if (!value || !elementText(value).trim()) return;
        const iso = originalIsoDate(cell, ns, Number(elementText(value)), dateSystem);
        if (iso) {
            value.children = [{kind:'text', value:iso}];
            setOoxmlAttribute(cell, ooxmlName('', 't', ''), 'd');
            writeDateExtension(cell, ns, undefined);
        }
        return;
    }
    if (ns !== OOXML_NAMESPACE.spreadsheetml || type !== 'd') return;
    const value = childOoxmlElements(cell, ns, 'v')[0];
    const iso = value && elementText(value);
    if (iso) {
        if (!isIso8601Date(iso)) throw new RangeError('Invalid XLSX date during conversion');
        value.children = [{kind:'text',value:String(xlsxIsoDateSerial(iso, dateSystem))}];
        writeDateExtension(cell, ns, iso);
    }
    setOoxmlAttribute(cell, ooxmlName('', 't', ''), undefined);
}

export function writeXlsxTypedCellContent(cell: OoxmlXmlElement, namespaceUri: string, content: XlsxTypedCellContentEdit, formula: XlsxFormulaEdit | undefined, dateSystem: XlsxDateSystem, cellReference: string): void {
    if (hasOpaqueValue(cell)) refuseOpaqueValue(cellReference);
    const serialDate = content.kind === 'date' && namespaceUri === OOXML_NAMESPACE.spreadsheetml;
    if (serialDate || cell.children.some(node => node.kind === 'element' && node.name.localName === 'extLst'))
        writeDateExtension(cell, namespaceUri, serialDate ? content.iso : undefined);
    const removable = new Set(['f', 'v', 'is']);
    let insertion = cell.children.findIndex((node) => node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && removable.has(node.name.localName));
    if (insertion < 0)
        insertion = cell.children.findIndex((node) => node.kind === 'element'
            && node.name.namespaceUri === namespaceUri && node.name.localName === 'extLst');
    if (insertion < 0)
        insertion = cell.children.length;
    cell.children = cell.children.filter((node) => !(node.kind === 'element'
        && node.name.namespaceUri === namespaceUri && removable.has(node.name.localName)));
    const nodes: OoxmlXmlNode[] = [];
    if (formula !== undefined) {
        nodes.push(createXlsxCellFormulaElement(cell.name.prefix, namespaceUri, cellReference, formula));
    }
    let storageType: XlsxCellStorageType | undefined;
    if (content.kind === 'number')
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', serializeXlsxNumberLiteral(content.value)));
    else if (content.kind === 'sharedString') {
        storageType = 's';
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', String(content.index)));
    }
    else if (content.kind === 'inlineString') {
        storageType = 'inlineStr';
        nodes.push(createXlsxRichStringElement(cell.name.prefix, namespaceUri, 'is', content.value));
    }
    else if (content.kind === 'boolean') {
        storageType = 'b';
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', content.value ? '1' : '0'));
    }
    else if (content.kind === 'error') {
        storageType = 'e';
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', content.code));
    }
    else if (content.kind === 'formulaString') {
        storageType = 'str';
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', encodeSpreadsheetText(content.value)));
    }
    else if (content.kind === 'date') {
        if (!serialDate) storageType = 'd';
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', serialDate
            ? String(xlsxIsoDateSerial(content.iso, dateSystem)) : content.iso));
    }
    else if (content.kind === 'serialDateTime') {
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', String(xlsxDateTimeToSerial(content.value, dateSystem))));
    }
    else if (content.kind === 'time') {
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', String(xlsxTimeToSerial(content.value))));
    }
    else if (content.kind === 'duration') {
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', String(xlsxDurationToSerial(content.value))));
    }
    setOoxmlAttribute(cell, ooxmlName('', 't', ''), storageType);
    cell.children.splice(Math.min(insertion, cell.children.length), 0, ...nodes);
}
function parseLexicalContent(storageType: XlsxCellStorageType, lexical: string, sharedStringCount: number): XlsxCellContentModel {
    if (storageType === 'n') {
        const value = parseXlsxNumberLiteral(lexical);
        if (Number.isNaN(value))
            throw new Error(`XLSX cell number is invalid: ${lexical}`);
        if (!Number.isFinite(value))
            return Object.freeze({ kind: 'error', code: '#NUM!', lexical });
        return Object.freeze({ kind: 'number', value, lexical });
    }
    if (storageType === 's') {
        if (!/^\d+$/u.test(lexical))
            throw new Error(`XLSX shared string index is invalid: ${lexical}`);
        const index = Number(lexical);
        if (!Number.isSafeInteger(index) || index >= sharedStringCount) {
            throw new Error(`XLSX shared string index is outside the shared string table: ${lexical}`);
        }
        return Object.freeze({ kind: 'sharedString', index });
    }
    if (storageType === 'b') {
        if (lexical !== '0' && lexical !== '1')
            throw new Error(`XLSX cell boolean is invalid: ${lexical}`);
        return Object.freeze({ kind: 'boolean', value: lexical === '1' });
    }
    if (storageType === 'e') {
        if (!isErrorCode(lexical))
            throw new Error(`XLSX cell error code is invalid: ${lexical}`);
        return Object.freeze({ kind: 'error', code: lexical });
    }
    if (storageType === 'str')
        return Object.freeze({ kind: 'formulaString', value: decodeSpreadsheetText(lexical) });
    if (storageType === 'd') {
        if (!isIso8601Date(lexical))
            throw new Error(`XLSX cell date is invalid: ${lexical}`);
        return Object.freeze({ kind: 'date', iso: lexical });
    }
    throw new Error(`XLSX inline string content must use an is element`);
}
function elementText(element: OoxmlXmlElement): string {
    if (childOoxmlElements(element).length > 0)
        throw new Error(`XLSX ${element.name.localName} must contain text only`);
    return element.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('');
}
function textElement(prefix: string, namespaceUri: string, localName: string, value: string): OoxmlXmlElement {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [], [{ kind: 'text', value }]);
}
function isStorageType(value: string): value is XlsxCellStorageType {
    return value === 'n' || value === 's' || value === 'inlineStr' || value === 'b'
        || value === 'e' || value === 'str' || value === 'd';
}
export function isErrorCode(value: string): value is XlsxCellErrorCode {
    return XLSX_CELL_ERROR_CODES.includes(value);
}
function isIso8601Date(value: string | undefined): boolean {
    if (typeof value !== 'string') return false;
    const match = /^(\d{4,})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?(?:Z|([+-])(\d{2}):(\d{2}))?)?$/u.exec(value);
    if (!match)
        return false;
    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);
    if (year < 1 || year > 9999 || month < 1 || month > 12 || day < 1 || day > daysInMonth(year, month))
        return false;
    if (match[4] !== undefined) {
        const hour = Number(match[4]);
        const minute = Number(match[5]);
        const second = Number(match[6]);
        if (hour > 23 || minute > 59 || second > 59)
            return false;
        if (match[9] !== undefined && (Number(match[9]) > 14 || Number(match[10]) > 59 || match[9] === '14' && match[10] !== '00'))
            return false;
    }
    return true;
}
function daysInMonth(year: number, month: number): number {
    if (month === 2)
        return year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0) ? 29 : 28;
    return [4, 6, 9, 11].includes(month) ? 30 : 31;
}
