// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/cellContent.mjs
import { encodeSpreadsheetText, decodeSpreadsheetText } from './spreadsheetText.js';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute, } from '@mokrew/document/opc/ooxml/xmlAst';
import { xlsxDateTimeToSerial, xlsxDurationToSerial, xlsxTimeToSerial, } from './dateSerial.js';
import { createXlsxRichStringElement, parseXlsxRichString, validateXlsxRichStringEdit, } from './richText.js';
import { createXlsxCellFormulaElement, parseXlsxCellFormula, validateXlsxFormulaEdit, } from './formula.js';
export const XLSX_CELL_ERROR_CODES = Object.freeze([
    '#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA',
    '#SPILL!', '#CALC!', '#CONNECT!', '#BLOCKED!', '#UNKNOWN!', '#FIELD!', '#PYTHON!',
]);
const CELL_CHILD_ORDER = new Map([['f', 0], ['v', 1], ['is', 2], ['extLst', 3]]);
export function parseXlsxCellContent(cell, namespaceUri, sharedStringCount, stableInlineStringId, cellReference, dynamicMetadata) {
    const rawType = getOoxmlAttribute(cell, undefined, 't') ?? 'n';
    if (!isStorageType(rawType))
        throw new Error(`XLSX cell type is invalid: ${rawType}`);
    const children = childOoxmlElements(cell);
    let previousOrder = -1;
    const occurrences = new Map();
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
    const content = lexical === undefined || noCache ? undefined : parseLexicalContent(rawType, lexical, sharedStringCount);
    return Object.freeze({
        storageType: rawType,
        ...(content ? { content } : {}),
        ...(formulaModel ? { formula: formulaModel } : {}),
    });
}
export function validateXlsxTypedCellContent(content, formula, sharedStringCount, dateSystem, cellReference) {
    if (!content || typeof content !== 'object')
        throw new TypeError('XLSX typed cell content must be an object');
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
    throw new TypeError(`XLSX typed cell kind is invalid: ${content.kind}`);
}
export function writeXlsxTypedCellContent(cell, namespaceUri, content, formula, dateSystem, cellReference) {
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
    const nodes = [];
    if (formula !== undefined) {
        nodes.push(createXlsxCellFormulaElement(cell.name.prefix, namespaceUri, cellReference, formula));
    }
    let storageType;
    if (content.kind === 'number')
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', String(content.value)));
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
        storageType = 'd';
        nodes.push(textElement(cell.name.prefix, namespaceUri, 'v', content.iso));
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
function parseLexicalContent(storageType, lexical, sharedStringCount) {
    if (storageType === 'n') {
        const value = Number(lexical);
        if (!lexical.trim() || !Number.isFinite(value))
            throw new Error(`XLSX cell number is invalid: ${lexical}`);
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
function elementText(element) {
    if (childOoxmlElements(element).length > 0)
        throw new Error(`XLSX ${element.name.localName} must contain text only`);
    return element.children.map((node) => node.kind === 'text' || node.kind === 'cdata' ? node.value : '').join('');
}
function textElement(prefix, namespaceUri, localName, value) {
    return ooxmlElement(ooxmlName(prefix, localName, namespaceUri), [], [{ kind: 'text', value }]);
}
function isStorageType(value) {
    return value === 'n' || value === 's' || value === 'inlineStr' || value === 'b'
        || value === 'e' || value === 'str' || value === 'd';
}
function isErrorCode(value) {
    return XLSX_CELL_ERROR_CODES.includes(value);
}
function isIso8601Date(value) {
    const match = /^(\d{4,})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2}):(\d{2})(?:\.(\d+))?(?:Z|([+-])(\d{2}):(\d{2}))?)?$/u.exec(value);
    if (!match)
        return false;
    const year = Number(match[1]);
    const month = Number(match[2]);
    const day = Number(match[3]);
    if (month < 1 || month > 12 || day < 1 || day > daysInMonth(year, month))
        return false;
    if (match[4] !== undefined) {
        const hour = Number(match[4]);
        const minute = Number(match[5]);
        const second = Number(match[6]);
        if (hour > 23 || minute > 59 || second > 59)
            return false;
        if (match[9] !== undefined && (Number(match[9]) > 14 || Number(match[10]) > 59))
            return false;
    }
    return true;
}
function daysInMonth(year, month) {
    if (month === 2)
        return year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0) ? 29 : 28;
    return [4, 6, 9, 11].includes(month) ? 30 : 31;
}
