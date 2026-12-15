// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/spreadsheet/formulaLanguage.mjs
import { MAX_XLSX_ROW, parseXlsxCellReference } from './cell-reference.js';

const MAX_FORMULA_LENGTH = 8_192;
const BINARY_PRECEDENCE = Object.freeze(new Map([
    ['=', 10], ['<>', 10], ['<', 10], ['<=', 10], ['>', 10], ['>=', 10],
    ['&', 20], ['+', 30], ['-', 30], ['*', 40], ['/', 40], ['^', 50],
]));
const REFERENCE_PRECEDENCE = new Map([[':', 100], [' ', 95], [',', 90]]);
const REFERENCE_KINDS = new Set(['reference', 'axisRange', 'range', 'structured', 'name', 'union', 'intersection', 'spill']);
const SPILL_PRECEDENCE = 110;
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

export function tokenizeXlsxFormula(source) {
    if (typeof source !== 'string')
        throw new TypeError('XLSX formula must be a string');
    let index = source.startsWith('=') ? 1 : 0;
    if (source.length === index || source.length - index > MAX_FORMULA_LENGTH)
        throw new RangeError(`XLSX formula must contain 1 to ${MAX_FORMULA_LENGTH} characters`);
    const formula = source;
    const tokens = [];
    while (index < formula.length) {
        const character = formula[index];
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
        const qualifier = qualifiedSheet(rest);
        if (qualifier) {
            index += qualifier.raw.length;
            tokens.push(token('sheet', qualifier.scope.sheet ?? '', start, index, { scope: qualifier.scope }));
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
            tokens.push(token('structured', raw, start, index, { selector: tableSelector(raw, start) }));
            continue;
        }
        if (character === '#') {
            const match = /^#[A-Z0-9_\/]+[!?]?/iu.exec(formula.slice(index));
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
            tokens.push(token('axisRange', axis.start + ':' + axis.end, start, index, { axis: axis.kind, first: axis.start, last: axis.end }));
            continue;
        }
        const cell = /^\$?[A-Z]{1,3}\$?[1-9]\d*(?![\p{L}\p{N}_.!?\[])/iu.exec(rest)?.[0];
        const suffix = cell && rest.slice(cell.length);
        if (cell && !suffix.startsWith('(') && !(/^(LOG10|ATAN2)$/iu.test(cell) && /^\s+\(/u.test(suffix)) && validCell(cell)) {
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
            index += identifier[0].length;
            tokens.push(token('identifier', identifier[0], start, index));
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
        formulaSyntax(`Unsupported XLSX formula token ${character}`, start);
    }
    tokens.push(token('eof', '', formula.length, formula.length));
    return Object.freeze(tokens);
}

function qualifiedSheet(source) {
    const quoted = /^'((?:[^']|'')+)'!/u.exec(source);
    const simple = /^(?:(?:\[[^\]\r\n]+\])?[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?|\[\d+\])!/u.exec(source);
    const raw = quoted?.[0] ?? simple?.[0];
    if (!raw) return;
    const name = quoted ? quoted[1].replaceAll("''", "'") : raw.slice(0, -1);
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

function validCell(value) {
    try { parseXlsxCellReference(value.replaceAll('$', '')); return true; }
    catch { return false; }
}

function axisRange(source) {
    const column = /^(\$?[A-Z]{1,3})\s*:\s*(\$?[A-Z]{1,3})(?![\p{L}\p{N}_.!?\[])/iu.exec(source);
    if (column && [column[1], column[2]].every(value => validCell(value + '1')))
        return { kind: 'column', length: column[0].length, start: column[1].toUpperCase(), end: column[2].toUpperCase() };
    const row = /^(\$?[1-9]\d*)\s*:\s*(\$?[1-9]\d*)(?![\d.Ee!])/u.exec(source);
    if (row && [row[1], row[2]].every(value => Number(value.replace('$', '')) <= MAX_XLSX_ROW))
        return { kind: 'row', length: row[0].length, start: row[1], end: row[2] };
}

function bracketEnd(source, start) {
    let depth = 0;
    for (let index = start; index < source.length; index += 1) {
        const char = source[index];
        if (char === "'" && /['\[\]#@]/u.test(source[index + 1] ?? '')) { index += 1; continue; }
        if (char === '[') depth += 1;
        if (char === ']' && --depth === 0) return index + 1;
    }
    formulaSyntax('Unterminated XLSX structured reference', start);
}

function tableSelector(raw, offset) {
    let inner = raw.slice(1, -1).trim();
    const sections = [];
    const columns = [];
    if (inner.startsWith('@')) { sections.push('thisRow'); inner = inner.slice(1).trimStart(); }
    function consume(item) {
        const section = TABLE_SECTIONS.get(item.toLowerCase());
        if (section) { sections.push(section); return 'section'; }
        if (item.startsWith('#')) formulaSyntax('Unknown XLSX table section', offset);
        if (!item.length) formulaSyntax('Missing XLSX table column name', offset);
        columns.push(item.replace(/'(['\[\]#@])/gu, '$1'));
        return 'column';
    }
    if (inner.startsWith('[')) {
        let pending = '';
        let previous;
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
            pending = inner[index++];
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

export function parseXlsxFormula(source) {
    return inspectXlsxFormula(source).expression;
}

export function inspectXlsxFormula(source) {
    const tokens = tokenizeXlsxFormula(source);
    const parser = new FormulaParser(source, tokens);
    const ast = parser.expression(0);
    parser.expect('eof');
    return Object.freeze({ source, tokens, expression: ast });
}

const storedNamespaces=new Map([
    ...'ROUNDBANK REGEXP SUBSTITUTES SHEETSNAME REPTARRAY BOOKNAME'.split(' ').map(name=>[name,'_wpsfn.']),
    ...'REGEXEXTRACT REGEXTEST REGEXREPLACE PERCENTOF GROUPBY PIVOTBY TRIMRANGE ARRAYTOTEXT VALUETOTEXT'.split(' ').map(name=>[name,'_xlfn.']),
]);
export function xlsxStoredFormulaText(source, functionNamespaces?: ReadonlyMap<string, string>) {
    if (!/[#@(]/u.test(source)) return source;
    const edits = [];
    try {
        const parser = new FormulaParser(source, tokenizeXlsxFormula(source), edits, functionNamespaces);
        parser.expression(0);
        parser.expect('eof');
    } catch { return source; }
    let result = source;
    for (const [start, end, replacement] of edits.sort((a, b) => b[0] - a[0])) {
        result = result.slice(0, start) + replacement + result.slice(end);
    }
    return result;
}

export function diagnoseXlsxFormula(source) {
    try {
        parseXlsxFormula(source);
        return Object.freeze({ valid: true, diagnostics: Object.freeze([]) });
    }
    catch (reason) {
        const message = reason instanceof Error ? reason.message : String(reason);
        const offset = Number.isSafeInteger(reason?.offset)
            ? reason.offset
            : Number(/offset (\d+)/u.exec(message)?.[1] ?? 0);
        return Object.freeze({
            valid: false,
            diagnostics: Object.freeze([Object.freeze({ severity: 'error', message, offset })]),
        });
    }
}

class FormulaParser {
    index = 0;
    constructor(source, tokens, storageEdits, functionNamespaces) {
        this.source = source;
        this.tokens = tokens;
        this.storageEdits = storageEdits;
        this.functionNamespaces = functionNamespaces;
    }
    current() {
        return this.tokens[this.index];
    }
    take() {
        return this.tokens[this.index++];
    }
    match(value) {
        const token = this.current();
        if (token.type !== 'operator' || token.value !== value)
            return false;
        this.index += 1;
        return true;
    }
    expect(type, value) {
        const current = this.current();
        if (current.type !== type || (value !== undefined && current.value !== value))
            formulaSyntax(`Expected ${value ?? type}, found ${current.value || current.type}`, current.start);
        return this.take();
    }
    arguments(functionName) {
        const args = [];
        const outerBindings = this.localBindings;
        const bind = this.functionNamespaces && (functionName === 'LET' || functionName === 'LAMBDA');
        if (bind) this.localBindings = new Set(outerBindings);
        if (!this.match(')')) {
            while (true) {
                const token = this.current();
                if (token.type === 'operator' && [',', ')'].includes(token.value)) args.push(node('missing', {}));
                else {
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
                if (bind && (functionName === 'LAMBDA' || args.length % 2 === 0)) {
                    const param = args[args.length - (functionName === 'LAMBDA' ? 1 : 2)];
                    if (param.kind === 'name' && !param.sheet) this.localBindings.add(param.name.toUpperCase());
                }
                this.expect('operator', ',');
            }
        }
        if (bind) this.localBindings = outerBindings;
        return Object.freeze(args);
    }
    expression(minimum, allowUnion = true, cubeMemberArray = false) {
        const start = this.current().start;
        let left = this.prefix(allowUnion, cubeMemberArray);
        while (true) {
            const current = this.current();
            if (current.value === '(' && current.start === this.tokens[this.index - 1]?.end
                && ['call','invoke','group'].includes(left.kind)) {
                this.take();
                left = node('invoke', { callee: left, arguments: this.arguments() });
                continue;
            }
            if (current.value === '#') {
                if (SPILL_PRECEDENCE < minimum) break;
                if (!referenceOperand(left) || left.kind === 'spill') formulaSyntax('XLSX spill operator requires an anchor reference', current.start);
                this.take();
                this.storageEdits?.push([start, start, '_xlfn.ANCHORARRAY('], [current.start, current.end, ')']);
                left = node('spill', { operand: left });
                continue;
            }
            const possibleReference = ['reference', 'sheet', 'axisRange', 'structured', 'identifier'].includes(current.type) || current.value === '(';
            const intersection = referenceOperand(left) && possibleReference
                && this.source.slice(this.tokens[this.index - 1]?.end, current.start).includes(' ');
            const op = current.value === ':' || allowUnion && current.value === ',' ? current.value : intersection ? ' ' : undefined;
            const referencePrecedence = REFERENCE_PRECEDENCE.get(op);
            if (referencePrecedence !== undefined) {
                if (referencePrecedence < minimum) break;
                if (op !== ' ') this.take();
                const right = this.expression(referencePrecedence + 1, allowUnion);
                if (!referenceOperand(left) || !referenceOperand(right)) formulaSyntax('XLSX reference operator requires references', current.start);
                const kind = op === ':' ? 'range' : op === ' ' ? 'intersection' : 'union';
                left = kind === 'range' ? node(kind, { start: left, end: right, ...(left.sheet === undefined ? {} : { sheet: left.sheet }) })
                    : node(kind, { left, right });
                continue;
            }
            if (current.value === '%') {
                if (70 < minimum)
                    break;
                this.take();
                left = node('percent', { operand: left });
                continue;
            }
            const precedence = BINARY_PRECEDENCE.get(current.value);
            if (precedence === undefined || precedence < minimum)
                break;
            this.take();
            const right = this.expression(precedence + 1, allowUnion);
            left = node('binary', { operator: current.value, left, right });
        }
        return left;
    }
    prefix(allowUnion, cubeMemberArray) {
        let current = this.take();
        let scope = {};
        if (current.type === 'sheet') { scope = current.scope; current = this.take(); }
        if (Object.keys(scope).length && !['reference', 'axisRange', 'identifier', 'error', 'structured'].includes(current.type))
            formulaSyntax('Expected an XLSX reference after the qualifier', current.start);
        if (current.type === 'number')
            return node('number', { value: Number(current.value), lexical: current.value });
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
            if (!Object.keys(scope).length && this.match('(')) {
                const functionName = parseFunctionName(current.value);
                const prefix = !this.localBindings?.has(functionName.name) &&
                    (this.functionNamespaces?.get(functionName.name) ?? storedNamespaces.get(functionName.name));
                if (prefix && !functionName.namespace) this.storageEdits?.push([current.start,current.start,prefix]);
                return node('call', { ...functionName, arguments: this.arguments(functionName.name) });
            }
            if (!Object.keys(scope).length && (upper === 'TRUE' || upper === 'FALSE'))
                return node('boolean', { value: upper === 'TRUE' });
            return node('name', { name: current.value, ...scope });
        }
        if (current.value === '+' || current.value === '-' || current.value === '@') {
            const operand = this.expression(75, allowUnion);
            if (current.value === '@' && this.storageEdits) {
                const end = this.tokens[this.index - 1].end;
                this.storageEdits.push([current.start, current.end, '_xlfn.SINGLE('], [end, end, ')']);
            }
            return node('unary', { operator: current.value, operand });
        }
        if (current.value === '(') {
            const expression = this.expression(0);
            this.expect('operator', ')');
            return node('group', { expression });
        }
        if (current.value === '{') {
            const rows = [];
            let row = [];
            while (true) {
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
                rows.push(Object.freeze(row));
                if (this.match('}'))
                    break;
                this.expect('operator', ';');
                row = [];
            }
            const width = rows[0]?.length ?? 0;
            if (width === 0 || rows.some((candidate) => candidate.length !== width))
                formulaSyntax('XLSX array constant rows must have equal width', current.start);
            return node('array', { rows: Object.freeze(rows) });
        }
        formulaSyntax(`Unexpected XLSX formula token ${current.value || current.type}`, current.start);
    }
}

function arrayConstantItem(value) {
    return ['number', 'text', 'boolean'].includes(value.kind)
        || value.kind === 'error' && value.sheet === undefined && value.workbook === undefined
        || value.kind === 'unary' && value.operator === '-' && value.operand.kind === 'number';
}

function referenceOperand(value) {
    if (REFERENCE_KINDS.has(value.kind) || value.kind === 'error' && value.code === '#REF!') return true;
    if (value.kind === 'group') return referenceOperand(value.expression);
    return value.kind === 'call' && ['ANCHORARRAY', 'CHOOSE', 'IF', 'INDEX', 'INDIRECT', 'OFFSET', 'XLOOKUP'].includes(value.name);
}

export function serializeXlsxFormula(ast) {
    return serialize(ast, 0);
}

function serialize(ast, parentPrecedence) {
    if (ast.kind === 'number') return ast.lexical ?? String(ast.value);
    if (ast.kind === 'text') return `"${ast.value.replaceAll('"', '""')}"`;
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
        const result = serialize(ast.start ?? ast.left, precedence) + op + serialize(ast.end ?? ast.right, precedence + 1);
        return precedence < parentPrecedence ? '(' + result + ')' : result;
    }
    if (ast.kind === 'group') return `(${serialize(ast.expression, 0)})`;
    if (ast.kind === 'array') return `{${ast.rows.map((row) => row.map((value) => serialize(value, 0)).join(',')).join(';')}}`;
    if (ast.kind === 'call' || ast.kind === 'invoke') {
        const name = ast.kind === 'call' ? (ast.namespace ?? '') + ast.name : serialize(ast.callee, SPILL_PRECEDENCE);
        return `${name}(${ast.arguments.map(argument => serialize(argument, 0)).join(',')})`;
    }
    if (ast.kind === 'spill') return serialize(ast.operand, SPILL_PRECEDENCE) + '#';
    if (ast.kind === 'percent') return `${serialize(ast.operand, 70)}%`;
    if (ast.kind === 'unary') return `${ast.operator}${serialize(ast.operand, 75)}`;
    if (ast.kind === 'binary') {
        const precedence = BINARY_PRECEDENCE.get(ast.operator);
        const result = `${serialize(ast.left, precedence)}${ast.operator}${serialize(ast.right, precedence + 1)}`;
        return precedence < parentPrecedence ? `(${result})` : result;
    }
    throw new TypeError(`Unsupported XLSX formula AST node: ${ast.kind}`);
}

export function visitXlsxFormula(value, callback) {
    if (!callback(value))
        return;
    for (const child of childNodes(value))
        visitXlsxFormula(child, callback);
}
function childNodes(value) {
    if (value.kind === 'binary' || value.kind === 'union' || value.kind === 'intersection') return [value.left, value.right];
    if (value.kind === 'unary' || value.kind === 'percent' || value.kind === 'spill') return [value.operand];
    if (value.kind === 'group') return [value.expression];
    if (value.kind === 'call') return value.arguments;
    if (value.kind === 'invoke') return [value.callee, ...value.arguments];
    if (value.kind === 'array') return value.rows.flat();
    if (value.kind === 'range') return [value.start, value.end];
    return [];
}
function scopePrefix({ sheet, sheetEnd, workbook, workbookPath }) {
    if (sheet === undefined && workbook === undefined) return '';
    const name = (sheet ?? '') + (sheetEnd === undefined ? '' : ':' + sheetEnd);
    const value = (workbook === undefined ? '' : (workbookPath ?? '') + '[' + workbook + ']') + name;
    return (/^(?:\[\d+\])?(?:[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?)?$/u.test(value) ? value : "'" + value.replaceAll("'", "''") + "'") + '!';
}
function parseFunctionName(value) {
    const futureNamespace = /^_(?:xlfn\.(?:_xlws\.)?|wpsfn\.)/iu.exec(value)?.[0];
    if (futureNamespace && futureNamespace.length < value.length) {
        return Object.freeze({
            name: value.slice(futureNamespace.length).toUpperCase(),
            namespace: futureNamespace.toLowerCase(),
        });
    }
    return Object.freeze({ name: value.toUpperCase() });
}
function token(type, value, start, end, properties = {}) {
    return Object.freeze({ type, value, start, end, ...properties });
}
function node(kind, value) {
    return Object.freeze({ kind, ...value });
}
function formulaSyntax(message, offset) {
    const error = new SyntaxError(`${message} at offset ${offset}`);
    error.offset = offset;
    throw error;
}

function definition(name, category, minimumArguments, maximumArguments, summary) {
    return Object.freeze({ name, category, minimumArguments, maximumArguments, summary });
}
