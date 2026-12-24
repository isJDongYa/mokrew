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
import { parseXlsxNumberLiteral } from './number-literal.js';
export { parseXlsxNumberLiteral, serializeXlsxNumberLiteral } from './number-literal.js';
import { MAX_XLSX_ROW, parseXlsxCellReference } from './cell-reference.js';

const MAX_FORMULA_LENGTH = 8_192;
const BINARY_PRECEDENCE = Object.freeze(new Map([
    ['=', 10], ['<>', 10], ['<', 10], ['<=', 10], ['>', 10], ['>=', 10],
    ['&', 20], ['+', 30], ['-', 30], ['*', 40], ['/', 40], ['^', 50],
]));
const REFERENCE_PRECEDENCE = new Map([[':', 100], [' ', 95], [',', 90]]);
const REFERENCE_KINDS = new Set(['reference', 'axisRange', 'range', 'structured', 'name', 'union', 'intersection', 'spill']);
const SPILL_PRECEDENCE = 110;
const DOT_METHODS = new Set('GETFIELDNAMES GETFIELDS GETFIELDVALUES HASFIELD REMOVEFIELDS SETENTITYTEXT SETFIELDS SETICON SETNUMBERFORMAT'.split(' '));
const TABLE_SECTIONS = new Map([['#all', 'all'], ['#data', 'data'], ['#headers', 'headers'], ['#totals', 'totals'], ['#this row', 'thisRow']]);

export const XLSX_FORMULA_FUNCTION_CATALOG = Object.freeze([
    definition('MIDB', 'text', 3, 3, 'Substring by East Asian byte position'),
    definition('RIGHTB', 'text', 1, 2, 'Rightmost characters by East Asian byte length'),
    definition('PHONETIC', 'text', 1, 1, 'Phonetic guides from a local reference'),
    definition('ABS', 'math', 1, 1, 'Absolute value'),
    definition('AND', 'logical', 1, 255, 'True when every argument is true'),
    definition('AVERAGE', 'statistical', 1, 255, 'Arithmetic mean'),
    definition('AVERAGEIF', 'statistical', 2, 3, 'Average cells that meet one criterion'),
    definition('AVERAGEIFS', 'statistical', 3, 255, 'Average cells that meet multiple criteria'),
    definition('CHOOSE', 'lookup-reference', 2, 255, 'Choose a value by index'),
    definition('CONCAT', 'text', 1, 253, 'Concatenate text values'),
    definition('CONCATENATE', 'compatibility', 1, 255, 'Concatenate text values'),
    definition('COUNT', 'statistical', 1, 255, 'Count numeric values'),
    definition('COUNTIF', 'statistical', 2, 2, 'Count cells that meet one criterion'),
    definition('COUNTIFS', 'statistical', 2, 254, 'Count cells that meet multiple criteria'),
    definition('COUNTA', 'statistical', 1, 255, 'Count nonblank values'),
    definition('DATE', 'date-time', 3, 3, 'Create a date serial'),
    definition('EXACT', 'text', 2, 2, 'Compare text with case sensitivity'),
    definition('FIND', 'text', 2, 3, 'Find case-sensitive text'),
    definition('IF', 'logical', 2, 3, 'Choose a value by condition'),
    definition('IFERROR', 'logical', 2, 2, 'Replace an error value'),
    definition('IFNA', 'logical', 2, 2, 'Replace an #N/A value'),
    definition('IFS', 'logical', 2, 254, 'Return the result for the first true condition'),
    definition('HLOOKUP', 'lookup-reference', 3, 4, 'Look up a value in the first row of a table'),
    definition('INDEX', 'lookup-reference', 2, 4, 'Return a value by row and column position'),
    definition('INT', 'math', 1, 1, 'Round down to an integer'),
    definition('ISBLANK', 'information', 1, 1, 'Test whether a value is blank'),
    definition('ISERROR', 'information', 1, 1, 'Test whether a value is an error'),
    definition('ISLOGICAL', 'information', 1, 1, 'Test whether a value is logical'),
    definition('ISNA', 'information', 1, 1, 'Test whether a value is #N/A'),
    definition('ISNUMBER', 'information', 1, 1, 'Test whether a value is numeric'),
    definition('ISTEXT', 'information', 1, 1, 'Test whether a value is text'),
    definition('LEFT', 'text', 1, 2, 'Take characters from the left'),
    definition('LEN', 'text', 1, 1, 'Count text characters'),
    definition('JIS', 'text', 1, 1, 'Convert half-width letters and katakana to full-width characters'),
    definition('LOWER', 'text', 1, 1, 'Convert text to lowercase'),
    definition('MAXIFS', 'statistical', 3, 255, 'Maximum for matching rows'),
    definition('MINIFS', 'statistical', 3, 255, 'Minimum for matching rows'),
    definition('AGGREGATE', 'math', 3, 255, 'Aggregate with hidden row and error options'),
    definition('TAKE', 'lookup-reference', 2, 3, 'First or last rows and columns'),
    definition('VSTACK', 'lookup-reference', 1, 255, 'Stack arrays vertically'),
    definition('RMB', 'text', 1, 2, 'Format an amount in yuan'),
    definition('MAX', 'statistical', 1, 255, 'Largest numeric value'),
    definition('MATCH', 'lookup-reference', 2, 3, 'Return the position of a lookup value'),
    definition('MID', 'text', 3, 3, 'Take characters from the middle'),
    definition('MIN', 'statistical', 1, 255, 'Smallest numeric value'),
    definition('MOD', 'math', 2, 2, 'Remainder after division'),
    definition('NA', 'information', 0, 0, 'Return the #N/A error value'),
    definition('NOT', 'logical', 1, 1, 'Invert a logical value'),
    definition('NOW', 'date-time', 0, 0, 'Current date and time'),
    definition('OR', 'logical', 1, 255, 'True when any argument is true'),
    definition('POWER', 'math', 2, 2, 'Raise a value to a power'),
    definition('RAND', 'math', 0, 0, 'Random value from zero to one'),
    definition('RANDBETWEEN', 'math', 2, 2, 'Random integer in a range'),
    definition('REPLACE', 'text', 4, 4, 'Replace text by character position'),
    definition('RIGHT', 'text', 1, 2, 'Take characters from the right'),
    definition('ROUND', 'math', 2, 2, 'Round to a number of digits'),
    definition('ROUNDDOWN', 'math', 2, 2, 'Round toward zero'),
    definition('ROUNDUP', 'math', 2, 2, 'Round away from zero'),
    definition('SEARCH', 'text', 2, 3, 'Find case-insensitive text with wildcards'),
    definition('SQRT', 'math', 1, 1, 'Positive square root'),
    definition('SUBSTITUTE', 'text', 3, 4, 'Replace matching text occurrences'),
    definition('SUM', 'math', 1, 255, 'Sum numeric values'),
    definition('SUMIF', 'math', 2, 3, 'Sum cells that meet one criterion'),
    definition('SUMIFS', 'math', 3, 255, 'Sum cells that meet multiple criteria'),
    definition('SWITCH', 'logical', 3, 254, 'Match an expression and return its paired result'),
    definition('TEXTJOIN', 'text', 3, 254, 'Join text values with a delimiter'),
    definition('TIME', 'date-time', 3, 3, 'Create a time serial'),
    definition('TODAY', 'date-time', 0, 0, 'Current date'),
    definition('TRIM', 'text', 1, 1, 'Normalize spaces in text'),
    definition('TYPE', 'information', 1, 1, 'Return the value type code'),
    definition('UPPER', 'text', 1, 1, 'Convert text to uppercase'),
    definition('VLOOKUP', 'lookup-reference', 3, 4, 'Look up a value in the first column of a table'),
    definition('XLOOKUP', 'lookup-reference', 3, 6, 'Look up a value and return the corresponding result'),
]);

export function tokenizeXlsxFormula(source: string) {
    if (typeof source !== 'string')
        throw new TypeError('XLSX formula must be a string');
    let index = source.startsWith('=') ? 1 : 0;
    if (source.length === index || source.length - index > MAX_FORMULA_LENGTH) {
        const offset = Math.min(source.length, index + MAX_FORMULA_LENGTH);
        throw Object.assign(new RangeError(`XLSX formula must contain 1 to ${MAX_FORMULA_LENGTH} characters`), { offset });
    }
    const formula = source;
    const tokens: FormulaToken[] = [];
    while (index < formula.length) {
        const character = itemAt(formula, index);
        if (/\s/u.test(character)) {
            index += 1;
            continue;
        }
        const start = index;
        if (character === '"') {
            let value = '';
            index += 1;
            let closed = false;
            while (index < formula.length) {
                if (formula[index] === '"') {
                    if (formula[index + 1] === '"') {
                        value += '"';
                        index += 2;
                        continue;
                    }
                    index += 1;
                    closed = true;
                    break;
                }
                value += formula[index++];
            }
            if (!closed)
                formulaSyntax('Unterminated XLSX formula string', start);
            tokens.push(token('string', value, start, index));
            continue;
        }
        const rest = formula.slice(index);
        // A dot after a primary designates a field or an object method. Keep
        // dotted function identifiers (ECMA.CEILING, _xlfn.*) intact.
        if (character === '.' && tokens.at(-1)?.end === start) {
            const member = /^\.(\[(?:[^\]\r\n]|\]\])+\]|[\p{L}_][\p{L}\p{M}\p{N}_]*)/u.exec(rest);
            if (member) {
                index += member[0].length;
                tokens.push(token('member',itemAt(member, 1),start,index));
                continue;
            }
        }
        // A PQSOURCE operand is a raw GUID, not a subtraction expression.
        if (tokens.at(-1)?.value === '(' && /^(?:_xlfn\.)?PQSOURCE$/iu.test(tokens.at(-2)?.value ?? '')) {
            const guid = /^[a-f\d]{8}(?:-[a-f\d]{4}){3}-[a-f\d]{12}(?=\s*\))/iu.exec(rest)?.[0];
            if (guid) {
                index += guid.length;
                tokens.push(token('guid',guid,start,index));
                continue;
            }
        }
        const qualifier = qualifiedSheet(rest);
        if (qualifier) {
            index += qualifier.raw.length;
            tokens.push(Object.freeze({ type: 'sheet', value: qualifier.scope.sheet ?? '', start, end: index, scope: qualifier.scope }));
            continue;
        }
        if (character === '[') {
            const member = /^\[(?:[^\]\r\n]|\]\])+\](?:\.\[(?:[^\]\r\n]|\]\])+\])+/u.exec(rest)?.[0];
            if (member) {
                index += member.length;
                tokens.push(token('cube-member', member, start, index));
                continue;
            }
            index = bracketEnd(formula, index);
            const raw = formula.slice(start, index);
            tokens.push(Object.freeze({ type: 'structured', value: raw, start, end: index, selector: tableSelector(raw, start) }));
            continue;
        }
        if (character === '#') {
            // Only #DIV/0! and #N/A contain a slash. A following division
            // must still be an operator after whitespace is normalized.
            const match = /^#(?:DIV\/0!|N\/A|[A-Z0-9_]+[!?]?)/iu.exec(rest);
            if (match) {
                index += match[0].length;
                tokens.push(token('error', match[0].toUpperCase(), start, index));
            } else {
                index += 1;
                tokens.push(token('operator', '#', start, index));
            }
            continue;
        }
        const axis = axisRange(rest);
        if (axis) {
            index += axis.length;
            tokens.push(Object.freeze({ type: 'axisRange', value: axis.start + ':' + axis.end, start, end: index, axis: axis.kind, first: axis.start, last: axis.end }));
            continue;
        }
        const cell = /^\$?[A-Z]{1,3}\$?[1-9]\d*(?![\p{L}\p{N}_!?\[]|\.(?![\p{L}_\[]))/iu.exec(rest)?.[0];
        if (cell && !rest.startsWith('(', cell.length) && validCell(cell)) {
            index += cell.length;
            tokens.push(token('reference', cell.toUpperCase(), start, index));
            continue;
        }
        const number = /^(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?/u.exec(formula.slice(index));
        if (number) {
            index += number[0].length;
            tokens.push(token('number', number[0], start, index));
            continue;
        }
        const identifier = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\?]*/u.exec(rest);
        if (identifier) {
            let name = identifier[0];
            const dot = name.lastIndexOf('.');
            if (dot > 0 && rest[name.length] === '(' && DOT_METHODS.has(name.slice(dot+1).toUpperCase()))
                name = name.slice(0,dot);
            index += name.length;
            tokens.push(token('identifier', name, start, index));
            continue;
        }
        const pair = formula.slice(index, index + 2);
        if (['<=', '>=', '<>'].includes(pair)) {
            index += 2;
            tokens.push(token('operator', pair, start, index));
            continue;
        }
        if ('+-*/^&%=<>:(),;{}@'.includes(character)) {
            index += 1;
            tokens.push(token('operator', character, start, index));
            continue;
        }
        formulaSyntax(`Unsupported XLSX formula token ${String.fromCodePoint(formula.codePointAt(start) ?? character.charCodeAt(0))}`, start);
    }
    tokens.push(token('eof', '', formula.length, formula.length));
    return Object.freeze(tokens);
}

function qualifiedSheet(source: string) {
    const quoted = /^'((?:[^']|'')+)'!/u.exec(source);
    const simple = /^(?:(?:\[[^\]\r\n]+\])?[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?|\[\d+\])!/u.exec(source);
    const raw = quoted?.[0] ?? simple?.[0];
    if (!raw) return;
    const name = quoted ? itemAt(quoted, 1).replaceAll("''", "'") : raw.slice(0, -1);
    const external = /^(.*?)\[([^\]]+)\](.*)$/u.exec(name);
    const authoredSheet = external?.[3] ?? name;
    const [sheet, sheetEnd] = authoredSheet.split(':');
    if (authoredSheet.split(':').length > 2 || (!sheet && !external)) return;
    const scope = {
        ...(sheet ? { sheet } : {}), ...(sheetEnd ? { sheetEnd } : {}),
        ...(external ? { workbook: external[2], ...(external[1] ? { workbookPath: external[1] } : {}) } : {}),
    };
    return { raw, scope: Object.freeze(scope) };
}

function validCell(value: string) {
    try { parseXlsxCellReference(value.replaceAll('$', '')); return true; }
    catch { return false; }
}

function axisRange(source: string) {
    const column = /^(\$?[A-Z]{1,3})\s*:\s*(\$?[A-Z]{1,3})(?![\p{L}\p{N}_.!?\[])/iu.exec(source);
    if (column && [column[1], column[2]].every(value => validCell(value + '1')))
        return { kind: 'column' as const, length: column[0].length, start: itemAt(column, 1).toUpperCase(), end: itemAt(column, 2).toUpperCase() };
    const row = /^(\$?[1-9]\d*)\s*:\s*(\$?[1-9]\d*)(?![\d.Ee!])/u.exec(source);
    if (row && [row[1], row[2]].every(value => value !== undefined && Number(value.replace('$', '')) <= MAX_XLSX_ROW))
        return { kind: 'row' as const, length: row[0].length, start: itemAt(row, 1), end: itemAt(row, 2) };
    return undefined;
}

function bracketEnd(source: string, start: number): number {
    let depth = 0;
    for (let index = start; index < source.length; index += 1) {
        const char = source[index];
        if (char === "'" && /['\[\]#@]/u.test(source[index + 1] ?? '')) { index += 1; continue; }
        if (char === '[') depth += 1;
        if (char === ']' && --depth === 0) return index + 1;
    }
    formulaSyntax('Unterminated XLSX structured reference', start);
}

function tableSelector(raw: string, offset: number) {
    let inner = raw.slice(1, -1).trim();
    const sections: string[] = [];
    const columns: string[] = [];
    if (inner.startsWith('@')) { sections.push('thisRow'); inner = inner.slice(1).trimStart(); }
    function consume(item: string) {
        const section = TABLE_SECTIONS.get(item.toLowerCase());
        if (section) { sections.push(section); return 'section'; }
        if (item.startsWith('#')) formulaSyntax('Unknown XLSX table section', offset);
        if (!item.length) formulaSyntax('Missing XLSX table column name', offset);
        columns.push(item.replace(/'(['\[\]#@])/gu, '$1'));
        return 'column';
    }
    if (inner.startsWith('[')) {
        let pending = '';
        let previous: string | undefined;
        for (let index = 0; index < inner.length;) {
            if (inner[index] !== '[') formulaSyntax('Expected an XLSX table selector', offset + index);
            const end = bracketEnd(inner, index);
            const kind = consume(inner.slice(index + 1, end - 1));
            if (pending === ':' && (previous !== 'column' || kind !== 'column')
                || pending === ',' && previous === 'column') formulaSyntax('Invalid XLSX table selector separator', offset + index);
            previous = kind;
            index = end;
            while (/\s/u.test(inner[index] ?? '')) index += 1;
            if (index === inner.length) break;
            pending = itemAt(inner, index++);
            while (/\s/u.test(inner[index] ?? '')) index += 1;
            if ((pending !== ',' && pending !== ':') || index === inner.length) formulaSyntax('Invalid XLSX table selector', offset + index);
        }
    } else if (inner) consume(inner);
    if (columns.length > 2 || new Set(sections).size !== sections.length
        || (sections.length > 1 && !['headers,data', 'data,totals'].includes(sections.join(',')))) {
        formulaSyntax('Invalid XLSX table selectors', offset);
    }
    return Object.freeze({ sections: Object.freeze(sections), ...(columns[0] ? { firstColumn: columns[0] } : {}),
        ...(columns[1] ? { lastColumn: columns[1] } : {}) });
}

// Keep lexical spelling outside the semantic node shape: it must not affect
// structural comparisons or leak into a formula rewritten by a visitor.
const formulaSources = new WeakMap<FormulaExpression, string>();

export function parseXlsxFormula(source: string) {
    return inspectXlsxFormula(source).expression;
}

export function inspectXlsxFormula(source: string, rangeStarts?: WeakMap<object, number>) {
    const tokens = tokenizeXlsxFormula(source);
    const parser = new FormulaParser(source, tokens);
    parser.rangeStarts = rangeStarts;
    const ast = parser.expression(0);
    parser.expect('eof');
    formulaSources.set(ast, source);
    return Object.freeze({ source, tokens, expression: ast });
}

const storedNamespaces=new Map([
    ...'ROUNDBANK REGEXP SUBSTITUTES SHEETSNAME REPTARRAY BOOKNAME'.split(' ').map((name): [string, string] => [name,'_wpsfn.']),
    ...'REGEXEXTRACT REGEXTEST REGEXREPLACE PERCENTOF GROUPBY PIVOTBY TRIMRANGE ARRAYTOTEXT VALUETOTEXT'.split(' ').map((name): [string, string] => [name,'_xlfn.']),
]);
export function xlsxStoredFormulaText(source: string, functionNamespaces?: ReadonlyMap<string, string>) {
    if (!/[#@(]/u.test(source)) return source;
    const edits: StorageEdit[] = [];
    try {
        const tokens = tokenizeXlsxFormula(source);
        const parser = new FormulaParser(source, tokens, edits, functionNamespaces);
        parser.expression(0);
        parser.expect('eof');
        // MS-OI29500 §3.2.3.1.1. The entry shorthand is a row selector,
        // not the implicit-intersection operator or part of a column name.
        for (const token of tokens) {
            if (token.type!=='structured' || token.selector?.sections[0]!=='thisRow') continue;
            const inner = token.value.slice(1,-1).trim();
            if (!inner.startsWith('@')) continue;
            const column = inner.slice(1).trimStart();
            const bounds = column.startsWith('[') ? column : '['+column+']';
            edits.push([token.start, token.end, column ? '[[#This Row],'+bounds+']' : '[#This Row]']);
        }
    } catch { return source; }
    let result = source;
    for (const [start, end, replacement] of edits.sort((a, b) => b[0] - a[0])) {
        result = result.slice(0, start) + replacement + result.slice(end);
    }
    return result;
}

// Local declarations and references share the same scope as name rewrites.
// Return exact token spans so a caller can preserve all other lexical content.
export function xlsxLocalNameTokens(source:string): readonly {start:number;end:number;value:string}[] {
    if (!/(?:LET|LAMBDA)\(/iu.test(source)) return [];
    const found: FormulaToken[] = [];
    try {
        const parser = new FormulaParser(source, tokenizeXlsxFormula(source));
        parser.declarationVisitor = token => found.push(token);
        parser.nameVisitor = (token, scope, call: unknown, bindings) => {
            if (!scope.sheet && !scope.sheetEnd && !scope.workbook && bindings?.has(localNameKey(token.value)))
                found.push(token);
        };
        parser.expression(0);
        parser.expect('eof');
    } catch { return []; }
    return found;
}

const localNameKey = (value: string) => value.replace(/^_xlpm\./iu, '').toLocaleLowerCase('und');

// Apply edits to lexical name tokens only, preserving all other spelling.
// LET and LAMBDA declarations are visible after their initializer, so a
// reference used in its own initializer still resolves in the outer scope.
export function rewriteXlsxFormulaNames(source: string, rewrite: (name: string, sheet: string | undefined, call: boolean) => string | undefined) {
    const tokens = tokenizeXlsxFormula(source);
    const parser = new FormulaParser(source, tokens);
    const edits: StorageEdit[] = [];
    parser.nameVisitor = (token, scope, call, bindings) => {
        if (scope.workbook || scope.sheetEnd || !scope.sheet && bindings?.has(localNameKey(token.value))) return;
        const next = rewrite(token.value, scope.sheet, call);
        if (!next || next === token.value) return;
        if (!scope.sheet && bindings?.has(localNameKey(next)))
            throw new Error(`改名后的引用会被局部变量 ${next} 遮蔽`);
        edits.push([token.start, token.end, next]);
    };
    parser.expression(0);
    parser.expect('eof');
    for (const [start,end,name] of edits.reverse()) source = source.slice(0,start) + name + source.slice(end);
    return source;
}

export function diagnoseXlsxFormula(source: string) {
    try {
        parseXlsxFormula(source);
        return Object.freeze({ valid: true, diagnostics: Object.freeze([]) });
    }
    catch (reason) {
        return Object.freeze({ valid: false, diagnostics: Object.freeze([xlsxFormulaDiagnostic(source, reason)]) });
    }
}

// Positions are UTF-16 code units, relative to exactly the supplied text.
// EOF has an empty selection. Never split a surrogate pair in a diagnostic.
export function xlsxFormulaDiagnostic(source: string, reason: unknown) {
    const message = reason instanceof Error ? reason.message : String(reason);
    const text = typeof source === 'string' ? source : '';
    const at = reason && typeof reason === 'object' && 'offset' in reason &&
        typeof reason.offset === 'number' && Number.isSafeInteger(reason.offset) ? reason.offset : 0;
    const offset = Math.min(text.length, Math.max(0, at));
    const width = (text.codePointAt(offset) ?? 0) > 0xFFFF ? 2 : 1;
    const endOffset = Math.min(text.length, offset + width);
    return Object.freeze({ severity: 'error', message, offset, endOffset });
}

interface FormulaScope {
    sheet?: string;
    sheetEnd?: string;
    workbook?: string;
    workbookPath?: string;
}

export type FormulaExpression = Readonly<FormulaScope & (
    | { kind: 'number'; value: number; lexical?: string }
    | { kind: 'text'; value: string; guid?: boolean }
    | { kind: 'cubeMember'; value: string }
    | { kind: 'boolean'; value: boolean }
    | { kind: 'error'; code: string }
    | { kind: 'missing' }
    | { kind: 'name'; name: string }
    | { kind: 'reference'; reference: string }
    | { kind: 'axisRange'; axis: 'row' | 'column'; first: string; last: string }
    | { kind: 'structured'; table?: string; selector: ReturnType<typeof tableSelector>; raw: string }
    | { kind: 'range'; start: FormulaExpression; end: FormulaExpression }
    | { kind: 'union' | 'intersection'; left: FormulaExpression; right: FormulaExpression }
    | { kind: 'binary'; left: FormulaExpression; operator: string; right: FormulaExpression }
    | { kind: 'unary'; operator: string; operand: FormulaExpression }
    | { kind: 'spill'; operand: FormulaExpression }
    | { kind: 'percent'; operand: FormulaExpression }
    | { kind: 'group'; expression: FormulaExpression }
    | { kind: 'array'; rows: readonly (readonly FormulaExpression[])[] }
    | { kind: 'call'; name: string; namespace?: string; arguments: readonly FormulaExpression[];
        member?: 'method' | 'field'; spelling?: string }
    | { kind: 'invoke'; callee: FormulaExpression; arguments: readonly FormulaExpression[] }
)>;

type PlainToken = 'string' | 'member' | 'guid' | 'cube-member' | 'error' | 'operator'
    | 'reference' | 'number' | 'identifier' | 'eof';
type FormulaToken = Readonly<{ value: string; start: number; end: number } & (
    | { type: PlainToken }
    | { type: 'sheet'; scope: FormulaScope }
    | { type: 'structured'; selector: ReturnType<typeof tableSelector> }
    | { type: 'axisRange'; axis: 'row' | 'column'; first: string; last: string }
)>;

type StorageEdit = [start: number, end: number, value: string];

class FormulaParser {
    readonly source: string;
    readonly tokens: readonly FormulaToken[];
    readonly storageEdits: StorageEdit[] | undefined;
    readonly functionNamespaces: ReadonlyMap<string, string> | undefined;
    rangeStarts: WeakMap<object, number> | undefined;
    closes?: Map<number, number>;
    localBindings: Set<string> | undefined;
    declaration?: FormulaToken;
    nameVisitor?: (token: FormulaToken, scope: FormulaScope, call: boolean, bindings?: ReadonlySet<string>) => void;
    declarationVisitor?: (token: FormulaToken) => void;
    index = 0;
    constructor(source: string, tokens: readonly FormulaToken[], storageEdits?: StorageEdit[], functionNamespaces?: ReadonlyMap<string, string>) {
        this.source = source;
        this.tokens = tokens;
        this.storageEdits = storageEdits;
        this.functionNamespaces = functionNamespaces;
    }
    current() {
        return itemAt(this.tokens, this.index);
    }
    take() {
        return itemAt(this.tokens, this.index++);
    }
    match(value: string) {
        const token = this.current();
        if (token.type !== 'operator' || token.value !== value)
            return false;
        this.index += 1;
        return true;
    }
    expect(type: string, value?: string) {
        const current = this.current();
        if (current.type !== type || (value !== undefined && current.value !== value))
            formulaSyntax(`Expected ${value ?? type}, found ${current.value || current.type}`, current.start);
        return this.take();
    }
    arguments(functionName?: string): readonly FormulaExpression[] {
        const args: FormulaExpression[] = [];
        const outerBindings = this.localBindings;
        const bind = (this.functionNamespaces || this.nameVisitor) && (functionName === 'LET' || functionName === 'LAMBDA');
        const innerBindings = bind ? new Set(outerBindings) : undefined;
        if (innerBindings) this.localBindings = innerBindings;
        if (!this.match(')')) {
            while (true) {
                const token = this.current();
                if (token.type === 'operator' && [',', ')'].includes(token.value)) args.push(node('missing', {}));
                else {
                    if (this.nameVisitor && bind && (functionName === 'LAMBDA' || args.length % 2 === 0)
                        && token.type === 'identifier' && this.tokens[this.index + 1]?.type === 'operator'
                        && this.tokens[this.index + 1]?.value === ',') this.declaration = token;
                    const value=this.expression(0, false, functionName === 'CUBEMEMBER' && args.length === 1);
                    if (this.storageEdits && value.kind==='name' && !value.sheet &&
                        (functionName==='GROUPBY' && args.length===2 || functionName==='PIVOTBY' && args.length===3) &&
                        /^(?:SUM|COUNT|COUNTA|AVERAGE|MAX|MIN|MEDIAN|PRODUCT|STDEV|VAR)$/iu.test(value.name)) {
                        this.storageEdits.push([token.start,token.start,'_xleta.']);
                    }
                    args.push(value);
                }
                if (this.match(')')) break;
                // LET binds a name only after its value expression. LAMBDA binds
                // each parameter for the body. Local calls are never future functions.
                if (innerBindings && (functionName === 'LAMBDA' || args.length % 2 === 0)) {
                    const param = itemAt(args, args.length - (functionName === 'LAMBDA' ? 1 : 2));
                    if (param.kind === 'name' && !param.sheet) innerBindings.add(localNameKey(param.name));
                }
                this.expect('operator', ',');
            }
        }
        if (bind && this.declarationVisitor) {
            const params = args.slice(0,-1).filter((_,i) => functionName === 'LAMBDA' || i%2 === 0);
            if (args.length > 253 || !args.length || functionName === 'LET' && (args.length < 3 || args.length%2 !== 1) ||
                params.some(p => p.kind !== 'name' || p.sheet || p.workbook))
                formulaSyntax('Invalid local binding', this.current().start);
            const keys = params.map(p => localNameKey(p.kind === 'name' ? p.name : ''));
            if (new Set(keys).size !== keys.length ||
                keys.some(key => key === 'r' || key === 'c' || key.includes('.') || !key || key.length > 255))
                formulaSyntax('Unsupported local binding', this.current().start);
        }
        if (bind) this.localBindings = outerBindings;
        return Object.freeze(args);
    }
    expression(minimum: number, allowUnion = true, cubeMemberArray = false): FormulaExpression {
        const start = this.current().start;
        let left = this.prefix(allowUnion, cubeMemberArray);
        if (left.kind === 'axisRange') this.rangeStarts?.set(left, start);
        while (true) {
            const current = this.current();
            // The receiver is an actual expression. Visiting the argument list
            // therefore visits its references during copy, move and calculation.
            if (current.type === 'member' && minimum <= 100 && current.start === this.tokens[this.index - 1]?.end) {
                this.take();
                const spelling = current.value;
                if (this.current().start === current.end && this.match('(')) {
                    const name = spelling.toUpperCase();
                    if (!DOT_METHODS.has(name)) formulaSyntax('Unknown XLSX value method',current.start);
                    left = node('call',{ name, member:'method', spelling,
                        arguments:Object.freeze([left,...this.arguments()]) });
                } else {
                    const field = spelling.startsWith('[') ? spelling.slice(1,-1).replaceAll(']]',']') : spelling;
                    left = node('call',{ name:'FIELDVALUE', member:'field', spelling,
                        arguments:Object.freeze([left,node('text',{value:field})]) });
                }
                continue;
            }
            // A string such as "+" or ":" is never an operator.
            const operator = current.type === 'operator' ? current.value : undefined;
            if (operator === '(' && current.start === this.tokens[this.index - 1]?.end
                && ['call','invoke','group'].includes(left.kind)) {
                this.take();
                left = node('invoke', { callee: left, arguments: this.arguments() });
                continue;
            }
            if (operator === '#') {
                if (SPILL_PRECEDENCE < minimum) break;
                if (!referenceOperand(left) || left.kind === 'spill') formulaSyntax('XLSX spill operator requires an anchor reference', current.start);
                this.take();
                this.storageEdits?.push([start, start, '_xlfn.ANCHORARRAY('], [current.start, current.end, ')']);
                left = node('spill', { operand: left });
                continue;
            }
            const possibleReference = ['reference', 'sheet', 'axisRange', 'structured', 'identifier'].includes(current.type)
                || operator === '(' || current.type === 'error' && current.value === '#REF!';
            const intersection = referenceOperand(left) && possibleReference
                && this.source.slice(this.tokens[this.index - 1]?.end, current.start).includes(' ');
            const op = operator === ':' || allowUnion && operator === ',' ? operator : intersection ? ' ' : undefined;
            const referencePrecedence = op === undefined ? undefined : REFERENCE_PRECEDENCE.get(op);
            if (referencePrecedence !== undefined) {
                if (referencePrecedence < minimum) break;
                if (op !== ' ') this.take();
                const right = this.expression(referencePrecedence + 1, allowUnion);
                if (!referenceOperand(left) || !referenceOperand(right)) formulaSyntax('XLSX reference operator requires references', current.start);
                const kind = op === ':' ? 'range' : op === ' ' ? 'intersection' : 'union';
                left = kind === 'range' ? node(kind, { start: left, end: right, ...(left.sheet === undefined ? {} : { sheet: left.sheet }) })
                    : node(kind, { left, right });
                if (kind === 'range') this.rangeStarts?.set(left, start);
                continue;
            }
            if (operator === '%') {
                if (70 < minimum)
                    break;
                this.take();
                left = node('percent', { operand: left });
                continue;
            }
            const precedence = operator === undefined ? undefined : BINARY_PRECEDENCE.get(operator);
            if (precedence === undefined || precedence < minimum)
                break;
            this.take();
            const right = this.expression(precedence + 1, allowUnion);
            left = node('binary', { operator: current.value, left, right });
        }
        return left;
    }
    prefix(allowUnion: boolean, cubeMemberArray: boolean): FormulaExpression {
        let current = this.take();
        let scope = {};
        if (current.type === 'sheet') { scope = current.scope; current = this.take(); }
        if (Object.keys(scope).length && !['reference', 'axisRange', 'identifier', 'error', 'structured'].includes(current.type))
            formulaSyntax('Expected an XLSX reference after the qualifier', current.start);
        if (current.type === 'number') {
            const value = parseXlsxNumberLiteral(current.value);
            return Number.isFinite(value) ? node('number', { value, lexical: current.value }) : node('error',{code:'#NUM!'});
        }
        if (current.type === 'guid') return node('text',{value:current.value, guid:true});
        if (current.type === 'string')
            return node('text', { value: current.value });
        if (current.type === 'error')
            return node('error', { code: current.value, ...scope });
        if (current.type === 'reference')
            return node('reference', { reference: current.value, ...scope });
        if (current.type === 'axisRange')
            return node('axisRange', { axis: current.axis, first: current.first, last: current.last, ...scope });
        if (current.type === 'structured')
            return node('structured', { selector: current.selector, raw: current.value, ...scope });
        if (current.type === 'identifier') {
            const upper = current.value.toUpperCase();
            const following = this.current();
            if (following.type === 'structured' && current.end === following.start) {
                this.take();
                return node('structured', { table: current.value, selector: following.selector, raw: following.value, ...scope });
            }
            // With a space, a name followed by a parenthesized reference
            // is an intersection, not a function invocation (P1 §18.17.2).
            if (!Object.keys(scope).length && current.end === following.start && this.match('(')) {
                const functionName = parseFunctionName(current.value);
                const local = !functionName.namespace && this.localBindings?.has(localNameKey(current.value));
                const prefix = !local &&
                    (this.functionNamespaces?.get(functionName.name) ?? storedNamespaces.get(functionName.name));
                if (prefix && !functionName.namespace) this.storageEdits?.push([current.start,current.start,prefix]);
                if (!functionName.namespace) this.nameVisitor?.(current, scope, true, this.localBindings);
                const scoped = !functionName.namespace || functionName.namespace === '_xlfn.';
                return node('call', { ...functionName, arguments: this.arguments(local || !scoped ? undefined : functionName.name) });
            }
            if (!Object.keys(scope).length && (upper === 'TRUE' || upper === 'FALSE'))
                return node('boolean', { value: upper === 'TRUE' });
            if (current === this.declaration) this.declarationVisitor?.(current);
            else this.nameVisitor?.(current, scope, false, this.localBindings);
            return node('name', { name: current.value, ...scope });
        }
        if (current.value === '+' || current.value === '-' || current.value === '@') {
            const start = this.index - 1;
            while (this.current().type === 'operator' && ['+', '-', '@'].includes(this.current().value)) this.take();
            const last = this.index - 1;
            let operand = this.expression(75, allowUnion);
            for (let index = last; index >= start; index--) {
                const prefix = itemAt(this.tokens, index);
                if (prefix.value === '@' && this.storageEdits) {
                    const end = itemAt(this.tokens, this.index - 1).end;
                    this.storageEdits.push([prefix.start, prefix.end, '_xlfn.SINGLE('], [end, end, ')']);
                }
                operand = node('unary', { operator: prefix.value, operand });
            }
            return operand;
        }
        if (current.value === '(') {
            // Parse consecutive wrappers in one frame, but only when their
            // closing tokens are adjacent too. ((a)+b) still has two expressions.
            const outer = this.index - 1;
            if (this.current().type === 'operator' && this.current().value === '(') {
                if (!this.closes) {
                    this.closes = new Map<number, number>();
                    const stack: number[] = [];
                    for (const [i, token] of this.tokens.entries()) {
                        if (token.type !== 'operator') continue;
                        if (token.value === '(') stack.push(i);
                        if (token.value === ')') {
                    const opening = stack.pop();
                    if (opening !== undefined) this.closes.set(opening, i);
                }
                    }
                }
                const end = this.closes.get(outer);
                while (this.current().type === 'operator' && this.current().value === '(' &&
                       this.closes.get(this.index) === (end === undefined ? undefined : end - (this.index - outer))) this.take();
            }
            let count = this.index - outer;
            let expression = this.expression(0);
            while (count-- > 0) {
                this.expect('operator', ')');
                expression = node('group', { expression });
            }
            return expression;
        }
        if (current.value === '{') {
            const rows: (readonly FormulaExpression[])[] = [];
            let row: FormulaExpression[] = [];
            while (true) {
                if (rows.length && row.length === itemAt(rows, 0).length)
                    formulaSyntax('XLSX array constant rows must have equal width', this.current().start);
                // Part 1 §18.17.7.66 also prints a tuple whose array entries are
                // unquoted MDX names. They are lexical members only in this argument.
                if (cubeMemberArray && this.current().type === 'cube-member') {
                    row.push(node('cubeMember', { value: this.take().value }));
                } else {
                    const start = this.current().start;
                    const item = this.expression(0, false);
                    if (!arrayConstantItem(item)) formulaSyntax('XLSX array entries must be scalar constants', start);
                    row.push(item);
                }
                if (this.match(','))
                    continue;
                if (rows.length && row.length !== itemAt(rows, 0).length)
                    formulaSyntax('XLSX array constant rows must have equal width', this.current().start);
                rows.push(Object.freeze(row));
                if (this.match('}'))
                    break;
                this.expect('operator', ';');
                row = [];
            }
            return node('array', { rows: Object.freeze(rows) });
        }
        formulaSyntax(`Unexpected XLSX formula token ${current.value || current.type}`, current.start);
    }
}

function arrayConstantItem(value: FormulaExpression) {
    return ['number', 'text', 'boolean'].includes(value.kind)
        || value.kind === 'error' && value.sheet === undefined && value.workbook === undefined
        || value.kind === 'unary' && value.operator === '-' && value.operand.kind === 'number';
}

function referenceOperand(value: FormulaExpression) {
    while (value.kind === 'group') value = value.expression;
    if (REFERENCE_KINDS.has(value.kind) || value.kind === 'error' && value.code === '#REF!') return true;
    return value.kind === 'call' && ['ANCHORARRAY', 'CHOOSE', 'IF', 'INDEX', 'INDIRECT', 'OFFSET', 'XLOOKUP'].includes(value.name);
}

export function serializeXlsxFormula(ast: FormulaExpression, { preserveSource = false } = {}) {
    const source = preserveSource ? formulaSources.get(ast) : undefined;
    if (source !== undefined) return source;
    return serialize(ast, 0);
}

function serialize(ast: FormulaExpression, parentPrecedence: number): string {
    if (ast.kind === 'number') return ast.lexical ?? String(ast.value);
    if (ast.kind === 'text') return ast.guid ? ast.value : `"${ast.value.replaceAll('"', '""')}"`;
    if (ast.kind === 'cubeMember') return ast.value;
    if (ast.kind === 'boolean') return ast.value ? 'TRUE' : 'FALSE';
    if (ast.kind === 'error') return scopePrefix(ast) + ast.code;
    if (ast.kind === 'missing') return '';
    if (ast.kind === 'name') return scopePrefix(ast) + ast.name;
    if (ast.kind === 'reference') return scopePrefix(ast) + ast.reference;
    if (ast.kind === 'axisRange') return scopePrefix(ast) + ast.first + ':' + ast.last;
    if (ast.kind === 'structured') return scopePrefix(ast) + (ast.table ?? '') + ast.raw;
    if (ast.kind === 'range' || ast.kind === 'union' || ast.kind === 'intersection') {
        const op = ast.kind === 'range' ? ':' : ast.kind === 'union' ? ',' : ' ';
        const precedence = REFERENCE_PRECEDENCE.get(op);
        if (precedence === undefined) throw new SyntaxError('Invalid XLSX reference operator ' + op);
        const result = serialize(ast.kind === 'range' ? ast.start : ast.left, precedence)
            + op + serialize(ast.kind === 'range' ? ast.end : ast.right, precedence + 1);
        return precedence < parentPrecedence ? '(' + result + ')' : result;
    }
    if (ast.kind === 'group' || ast.kind === 'unary' || ast.kind === 'percent') {
        const before: string[] = [], after: string[] = [];
        let precedence = parentPrecedence;
        while (ast.kind === 'group' || ast.kind === 'unary' || ast.kind === 'percent') {
            if (ast.kind === 'group') { before.push('('); after.push(')'); precedence = 0; }
            else if (ast.kind === 'unary') { before.push(ast.operator); precedence = 75; }
            else { after.push('%'); precedence = 70; }
            ast = ast.kind === 'group' ? ast.expression : ast.operand;
        }
        return before.join('') + serialize(ast, precedence) + after.reverse().join('');
    }
    if (ast.kind === 'array') return `{${ast.rows.map(row => row.map(value => serialize(value, 0)).join(',')).join(';')}}`;
    if (ast.kind === 'call' || ast.kind === 'invoke') {
        if (ast.kind === 'call' && ast.member) {
            const access = serialize(itemAt(ast.arguments, 0), SPILL_PRECEDENCE) + '.' + ast.spelling;
            if (ast.member === 'field') return access;
            return access + '(' + ast.arguments.slice(1).map(arg=>serialize(arg,0)).join(',') + ')';
        }
        const name = ast.kind === 'call' ? (ast.namespace ?? '') + ast.name : serialize(ast.callee, SPILL_PRECEDENCE);
        return `${name}(${ast.arguments.map(argument => serialize(argument, 0)).join(',')})`;
    }
    if (ast.kind === 'spill') return serialize(ast.operand, SPILL_PRECEDENCE) + '#';
    if (ast.kind === 'binary') {
        const precedence = BINARY_PRECEDENCE.get(ast.operator);
        if (precedence === undefined) throw new SyntaxError('Invalid XLSX binary operator ' + ast.operator);
        const result = `${serialize(ast.left, precedence)}${ast.operator}${serialize(ast.right, precedence + 1)}`;
        return precedence < parentPrecedence ? `(${result})` : result;
    }
    throw unsupportedExpression(ast);
}

function unsupportedExpression(ast: { kind: string }) {
    return new TypeError('Unsupported XLSX formula AST node: ' + ast.kind);
}

export function visitXlsxFormula(value: FormulaExpression, callback: (node: FormulaExpression) => boolean | void) {
    const stack = [value];
    while (stack.length) {
        const item = stack.pop();
        if (!item || !callback(item)) continue;
        const children = childNodes(item);
        for (let i = children.length - 1; i >= 0; i--) stack.push(itemAt(children, i));
    }
}
function childNodes(value: FormulaExpression) {
    if (value.kind === 'binary' || value.kind === 'union' || value.kind === 'intersection') return [value.left, value.right];
    if (value.kind === 'unary' || value.kind === 'percent' || value.kind === 'spill') return [value.operand];
    if (value.kind === 'group') return [value.expression];
    if (value.kind === 'call') return value.arguments;
    if (value.kind === 'invoke') return [value.callee, ...value.arguments];
    if (value.kind === 'array') return value.rows.flat();
    if (value.kind === 'range') return [value.start, value.end];
    return [];
}
function scopePrefix({ sheet, sheetEnd, workbook, workbookPath }: FormulaScope) {
    if (sheet === undefined && workbook === undefined) return '';
    const name = (sheet ?? '') + (sheetEnd === undefined ? '' : ':' + sheetEnd);
    const value = (workbook === undefined ? '' : (workbookPath ?? '') + '[' + workbook + ']') + name;
    return (/^(?:\[\d+\])?(?:[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?)?$/u.test(value) ? value : "'" + value.replaceAll("'", "''") + "'") + '!';
}
function parseFunctionName(value: string): { name: string; namespace?: string } {
    const futureNamespace = /^_(?:xlfn\.(?:_xlws\.)?|wpsfn\.)/iu.exec(value)?.[0];
    if (futureNamespace && futureNamespace.length < value.length) {
        return Object.freeze({
            name: value.slice(futureNamespace.length).toUpperCase(),
            namespace: futureNamespace.toLowerCase(),
        });
    }
    return Object.freeze({ name: value.toUpperCase() });
}
function token(type: PlainToken, value: string, start: number, end: number): FormulaToken {
    return Object.freeze({ type, value, start, end });
}
function node<K extends FormulaExpression['kind'], const V extends object>(kind: K, value: V) {
    return Object.freeze({ kind, ...value });
}
function formulaSyntax(message: string, offset: number): never {
    const error = new SyntaxError(`${message} at offset ${offset}`);
    throw Object.assign(error, { offset });
}

function definition(name: string, category: string, minimumArguments: number, maximumArguments: number, summary: string) {
    return Object.freeze({ name, category, minimumArguments, maximumArguments, summary });
}
