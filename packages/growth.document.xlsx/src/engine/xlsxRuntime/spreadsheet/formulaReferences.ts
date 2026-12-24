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
  DecoratedA1Reference, XlsxDirectFormulaReference, XlsxFormulaGridMutation,
  XlsxFormulaGridRewriteOptions,
} from './spreadsheetTypes.js';
import type { OoxmlXmlDocument, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { readXlsxPartTree, writeXlsxPartTree } from '../opc/partTrees.js';
import { formatXlsxCellReference, parseXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW } from './cellReference.js';
import { transformXlsxGridCoordinate, transformXlsxGridInterval, validateXlsxGridMutation } from './referenceTransform.js';
import { detachedFormulaParts, rewriteFormulaHost, visitFormulaElements } from './formulaHosts.js';
import { syncCameraReferences } from './cameraLegacy.js';
import { renameDashboardCaption } from './chartSheetLinks.js';
import { rewriteConsolidationSources } from './consolidation.js';
export { internalHyperlinkLocation } from './formulaHosts.js';
/** Returns the sole A1 cell reference for assignment formulas such as A1 or 'Data 1'!$B$2. */
export function parseXlsxDirectFormulaReference(formula: string): XlsxDirectFormulaReference | undefined {
    let value = formula.trim();
    if (value.startsWith('='))
        value = value.slice(1).trim();
    let sheetName: string | undefined;
    if (value.startsWith("'")) {
        let name = '';
        let index = 1;
        for (; index < value.length; index += 1) {
            if (value[index] !== "'") {
                name += value[index];
                continue;
            }
            if (value[index + 1] === "'") {
                name += "'";
                index += 1;
                continue;
            }
            break;
        }
        if (value[index] !== "'" || value[index + 1] !== '!')
            return undefined;
        sheetName = name;
        value = value.slice(index + 2);
    }
    else {
        const separator = value.indexOf('!');
        if (separator >= 0) {
            const qualifier = value.slice(0, separator);
            if (!qualifier || qualifier.includes('[') || qualifier.includes(':')
                || !/^[\p{L}\p{N}_.\\]+$/u.test(qualifier))
                return undefined;
            sheetName = qualifier;
            value = value.slice(separator + 1);
        }
    }
    if (!/^\$?[A-Z]{1,3}\$?[1-9]\d*$/iu.test(value))
        return undefined;
    const cell = value.replaceAll('$', '').toUpperCase();
    try {
        return Object.freeze({ ...(sheetName ? { sheetName } : {}), cell: formatXlsxCellReference(parseXlsxCellReference(cell)) });
    }
    catch {
        return undefined;
    }
}
/**
 * Translates relative A1 references as Excel does when a normal formula cell is
 * copied. Quoted strings, structured-reference brackets, absolute axes, sheet
 * names, and external-workbook qualifiers are preserved.
 */
export function translateXlsxFormulaA1References(formula: string, rowDelta: number, columnDelta: number): string {
    if (!Number.isSafeInteger(rowDelta) || !Number.isSafeInteger(columnDelta)) {
        throw new TypeError('XLSX formula translation offsets must be safe integers');
    }
    if (rowDelta === 0 && columnDelta === 0)
        return formula;
    let output = '';
    let index = 0;
    while (index < formula.length) {
        const character = formula[index];
        if (character === '"') {
            const end = quotedStringEnd(formula, index);
            output += formula.slice(index, end);
            index = end;
            continue;
        }
        if (character === "'") {
            const token = quotedSheetToken(formula, index);
            if (token) {
                output += formula.slice(index, token.end + 1);
                index = token.end + 1;
                continue;
            }
        }
        if (character === '[') {
            const end = bracketEnd(formula, index);
            output += formula.slice(index, end);
            index = end;
            continue;
        }
        const reference = a1ReferenceToken(formula, index);
        if (!reference) {
            output += character;
            index += 1;
            continue;
        }
        output += translateA1Reference(reference.value, rowDelta, columnDelta);
        index = reference.end;
    }
    return output;
}
/** Rewrites A1 cell/range references for complete row or column insertion/deletion. */
export function rewriteXlsxFormulaGridReferences(formula: string, mutation: XlsxFormulaGridMutation, options: XlsxFormulaGridRewriteOptions = {}): string {
    validateXlsxGridMutation(mutation);
    let output = '';
    let index = 0;
    while (index < formula.length) {
        if (formula[index] === '"') {
            const end = quotedStringEnd(formula, index);
            output += formula.slice(index, end);
            index = end;
            continue;
        }
        const quoted = formula[index] === "'" ? quotedSheetToken(formula, index) : undefined;
        const unquoted = quoted ? undefined : unquotedSheetToken(formula, index);
        const qualifier = quoted ?? unquoted;
        if (qualifier) {
            const referenceStart = qualifier.end + 1;
            const token = gridReferenceToken(formula, referenceStart);
            if (token) {
                const rawQualifier = formula.slice(index, referenceStart);
                const external = qualifier.value.startsWith('[') || (index > 0 && formula[index - 1] === ']');
                const matches = !external && sheetQualifierMatches(qualifier.value, options.targetSheetName);
                output += matches ? rewriteGridReference(token.value, mutation, options.orthogonal, rawQualifier) : rawQualifier + token.value;
                index = token.end;
                continue;
            }
        }
        const token = gridReferenceToken(formula, index);
        if (token) {
            output += options.transformUnqualified === false
                ? token.value
                : rewriteGridReference(token.value, mutation, options.orthogonal);
            index = token.end;
            continue;
        }
        if (formula[index] === '[') {
            const end = bracketEnd(formula, index);
            output += formula.slice(index, end);
            index = end;
            continue;
        }
        output += formula[index];
        index += 1;
    }
    return output;
}
/** Retargets A1 dependencies on cells moved by Cut while preserving absolute markers. */
type Move = {sourceName:string;destinationName:string;sheetNames?:readonly string[];
    source:{start:{row:number;column:number};end:{row:number;column:number}};rowDelta:number;columnDelta:number};
type OrderChange={sheets:readonly {name:string}[]} & ({move:true;position:number}|{move?:false;position?:undefined});
export function rewriteXlsxMovedFormulaReferences(formula: string, move: Move, previousSheet: string | undefined, currentSheet: string | undefined) {
    let output = '';
    let index = 0;
    while (index < formula.length) {
        if (formula[index] === '"') {
            const end = quotedStringEnd(formula, index);
            output += formula.slice(index, end);
            index = end;
            continue;
        }
        const external = formula[index] === '[' ? unquotedExternalToken(formula, index) : undefined;
        const qualifier = external ?? (formula[index] === "'" ? quotedSheetToken(formula, index) : unquotedSheetToken(formula, index));
        const start = qualifier ? qualifier.end + 1 : index;
        const token = gridReferenceToken(formula, start);
        if (token) {
            const rawQualifier = formula.slice(index, start);
            const referenceSheet = qualifier?.value ?? previousSheet;
            const original = rawQualifier + token.value;
            if (referenceSheet && !referenceSheet.startsWith('[')) {
                const endpoints = a1RangeToken(token.value, 0)?.end === token.value.length
                    ? token.value.split(':').map(parseDecoratedA1Reference) : [];
                if (referenceSheet.includes(':')) {
                    output += movedSheetSpan(referenceSheet,token.value,endpoints,move) ?? original;
                    index = token.end;
                    continue;
                }
                const previousPrefix = !qualifier && currentSheet && !sameSheetName(currentSheet, referenceSheet)
                    ? quoteSheetToken(referenceSheet) + '!' : rawQualifier;
                const nextPrefix = qualifier && sameSheetName(referenceSheet, move.destinationName) ? rawQualifier
                    : !qualifier && currentSheet && sameSheetName(currentSheet, move.destinationName) ? ''
                        : quoteSheetToken(move.destinationName) + '!';
                output += endpoints.length && sameSheetName(referenceSheet, move.sourceName)
                    ? movedA1Areas(endpoints,move,previousPrefix,nextPrefix) : previousPrefix + token.value;
            } else {
                output += original;
            }
            index = token.end;
            continue;
        }
        const end = qualifier ? start : formula[index] === '[' ? bracketEnd(formula, index) : index + 1;
        output += formula.slice(index, end);
        index = end;
    }
    return output;
}
function movedSheetSpan(referenceSheet: string, token: string, endpoints: DecoratedA1Reference[], move: Move) {
    if (!move.sheetNames?.length || !endpoints.length) return;
    const [start,end]=referenceSheet.split(':',2);
    if (start===undefined || end===undefined)return;
    const first=move.sheetNames.findIndex((name: string)=>sameSheetName(name,start));
    const last=move.sheetNames.findIndex((name: string)=>sameSheetName(name,end));
    if (first<0 || last<0) return;
    const sheets=move.sheetNames.slice(Math.min(first,last),Math.max(first,last)+1);
    if (!sheets.some((name: string)=>sameSheetName(name,move.sourceName))) return;
    const before = quoteSheetToken(move.sourceName)+'!';
    const after = quoteSheetToken(move.destinationName)+'!';
    const relocated=movedA1Areas(endpoints,move,before,after);
    if (relocated===before+token) return;
    const ranges=sheets.map((name: string)=>sameSheetName(name,move.sourceName) ? relocated : quoteSheetToken(name)+'!'+token);
    return '('+ranges.join(',')+')';
}
function movedA1Areas(endpoints: DecoratedA1Reference[], move: Move, previousPrefix: string, nextPrefix: string) {
    const [first,last] = endpoints;
    if (!first) throw new Error('Missing XLSX range endpoint');
    const end = last ?? first;
    const top = Math.min(first.row,end.row), bottom = Math.max(first.row,end.row);
    const left = Math.min(first.column,end.column), right = Math.max(first.column,end.column);
    const movedTop = Math.max(top,move.source.start.row), movedBottom = Math.min(bottom,move.source.end.row);
    const movedLeft = Math.max(left,move.source.start.column), movedRight = Math.min(right,move.source.end.column);
    const format = (point: DecoratedA1Reference,row: number,column: number) => formatDecoratedA1Reference({...point,column: column},'row',row);
    const area = (prefix: string,r1: number,c1: number,r2: number,c2: number) => prefix+format(first,r1,c1)+(last ? ':'+format(end,r2,c2) : '');
    if (movedTop>movedBottom || movedLeft>movedRight) return area(previousPrefix,first.row,first.column,end.row,end.column);
    if (movedTop===top && movedBottom===bottom && movedLeft===left && movedRight===right) {
        return area(nextPrefix,first.row+move.rowDelta,first.column+move.columnDelta,end.row+move.rowDelta,end.column+move.columnDelta);
    }
    const movedRange:[number, number, number, number] = [movedTop+move.rowDelta,movedLeft+move.columnDelta,movedBottom+move.rowDelta,movedRight+move.columnDelta];
    const pieces: string[]=[];
    const append=(r1: number,c1: number,r2: number,c2: number)=>{
        if (r1>r2 || c1>c2) return;
        const nr1=Math.max(r1,movedRange[0]),nc1=Math.max(c1,movedRange[1]);
        const nr2=Math.min(r2,movedRange[2]),nc2=Math.min(c2,movedRange[3]);
        if (move.sourceName!==move.destinationName || nr1>nr2 || nc1>nc2) {
            pieces.push(area(previousPrefix,r1,c1,r2,c2));
            return;
        }
        if (r1<nr1) pieces.push(area(previousPrefix,r1,c1,nr1-1,c2));
        if (c1<nc1) pieces.push(area(previousPrefix,nr1,c1,nr2,nc1-1));
        if (nc2<c2) pieces.push(area(previousPrefix,nr1,nc2+1,nr2,c2));
        if (nr2<r2) pieces.push(area(previousPrefix,nr2+1,c1,r2,c2));
    };
    append(top,left,movedTop-1,right);
    append(movedTop,left,movedBottom,movedLeft-1);
    pieces.push(area(nextPrefix,...movedRange));
    append(movedTop,movedRight+1,movedBottom,right);
    append(movedBottom+1,left,bottom,right);
    if (pieces.length===1) return itemAt(pieces,0);
    return '('+pieces.join(',')+')';
}
function gridReferenceToken(formula: string, start: number): { readonly value: string; readonly end: number } | undefined {
    const cellRange = a1RangeToken(formula, start);
    if (cellRange)
        return cellRange;
    if (start > 0 && /[\p{L}\p{N}_.]/u.test(formula.charAt(start - 1)))
        return undefined;
    for (const pattern of [
        /^\$?[A-Z]{1,3}:\$?[A-Z]{1,3}/iu,
        /^\$?[1-9]\d*:\$?[1-9]\d*/u,
    ]) {
        const match = pattern.exec(formula.slice(start));
        if (!match)
            continue;
        const end = start + match[0].length;
        if (formula[end] !== undefined && /[\p{L}\p{N}_.]/u.test(formula[end]))
            continue;
        return { value: match[0], end };
    }
    return undefined;
}
function a1RangeToken(formula: string, start: number): { readonly value: string; readonly end: number } | undefined {
    const first = a1ReferenceToken(formula, start);
    if (!first)
        return undefined;
    if (formula[first.end] !== ':')
        return first;
    const second = a1ReferenceToken(formula, first.end + 1);
    if (!second)
        return first;
    return { value: formula.slice(start, second.end), end: second.end };
}
function rewriteGridReference(value: string, mutation: XlsxFormulaGridMutation, orthogonal: XlsxFormulaGridRewriteOptions['orthogonal'], qualifier = ''): string {
    if (orthogonal) return rewriteBandedGridReference(value, mutation, orthogonal, qualifier);
    return qualifier + rewriteWholeGridReference(value, mutation);
}
function rewriteBandedGridReference(value: string, mutation: XlsxFormulaGridMutation, orthogonal: NonNullable<XlsxFormulaGridRewriteOptions['orthogonal']>, qualifier: string) {
    if (a1RangeToken(value, 0)?.end !== value.length) return qualifier + value;
    const [first, last] = value.split(':').map(parseDecoratedA1Reference);
    if(!first)return qualifier+value;
    const end = last ?? first;
    const axis = mutation.axis;
    const opposite = axis === 'row' ? 'column' : 'row';
    if (end[axis] < mutation.start || first[opposite] > orthogonal.last || end[opposite] < orthogonal.first) return qualifier + value;
    const overlapStart = Math.max(first[opposite], orthogonal.first);
    const overlapEnd = Math.min(end[opposite], orthogonal.last);
    const maximum = axis === 'row' ? MAX_XLSX_ROW : MAX_XLSX_COLUMN;
    const adjusted = transformXlsxGridInterval(first[axis],end[axis],mutation);
    const parts: string[] = [];
    const append = (min: number, max: number, from: number, to: number) => {
        if (min>max || from>to || from>maximum) return;
        const start = formatDecoratedA1Reference({ ...first,[opposite]:min },axis,from);
        const finish = formatDecoratedA1Reference({ ...end,[opposite]:max },axis,Math.min(to,maximum));
        parts.push(qualifier+(last ? start+':'+finish : start));
    };
    append(first[opposite],overlapStart-1,first[axis],end[axis]);
    if (adjusted) append(overlapStart,overlapEnd,adjusted.start,adjusted.end);
    append(overlapEnd+1,end[opposite],first[axis],end[axis]);
    if (!parts.length) return '#REF!';
    return parts.length === 1 ? itemAt(parts,0) : '('+parts.join(',')+')';
}
function rewriteWholeGridReference(value: string, mutation: XlsxFormulaGridMutation) {
    if (/^\$?[A-Z]{1,3}:\$?[A-Z]{1,3}$/iu.test(value)) {
        if (mutation.axis !== 'column')
            return value;
        const [left,right]=value.split(':');
        if(!left || !right)return value;
        const start = parseWholeColumn(left);
        const end = parseWholeColumn(right);
        const transformed = transformXlsxGridInterval(start.coordinate, end.coordinate, mutation);
        if (!transformed)
            return '#REF!';
        return `${formatWholeColumn(start.absolute, transformed.start)}:${formatWholeColumn(end.absolute, transformed.end)}`;
    }
    if (/^\$?[1-9]\d*:\$?[1-9]\d*$/u.test(value)) {
        if (mutation.axis !== 'row')
            return value;
        const [left,right]=value.split(':');
        if(!left || !right)return value;
        const start = parseWholeRow(left);
        const end = parseWholeRow(right);
        const transformed = transformXlsxGridInterval(start.coordinate, end.coordinate, mutation);
        if (!transformed)
            return '#REF!';
        return `${formatWholeRow(start.absolute, transformed.start)}:${formatWholeRow(end.absolute, transformed.end)}`;
    }
    const parts = value.split(':');
    const first = parseDecoratedA1Reference(itemAt(parts, 0));
    if (parts.length === 1) {
        const transformed = transformXlsxGridCoordinate(mutation.axis === 'row' ? first.row : first.column, mutation);
        if (transformed === undefined)
            return '#REF!';
        return formatDecoratedA1Reference(first, mutation.axis, transformed);
    }
    const second = parseDecoratedA1Reference(itemAt(parts, 1));
    const interval = transformXlsxGridInterval(mutation.axis === 'row' ? first.row : first.column, mutation.axis === 'row' ? second.row : second.column, mutation);
    if (!interval)
        return '#REF!';
    return `${formatDecoratedA1Reference(first, mutation.axis, interval.start)}:${formatDecoratedA1Reference(second, mutation.axis, interval.end)}`;
}
function parseWholeColumn(value: string): { readonly coordinate: number; readonly absolute: boolean } {
    const match = /^(\$?)([A-Z]{1,3})$/iu.exec(value);
    if (!match) throw new Error('Malformed XLSX cell reference');
    return { coordinate: parseXlsxCellReference(`${match[2]}1`).column, absolute: match[1] === '$' };
}
function formatWholeColumn(absolute: boolean, coordinate: number): string {
    const column = formatXlsxCellReference({ column: coordinate, row: 1 }).slice(0,-1);
    return `${absolute ? '$' : ''}${column}`;
}
function parseWholeRow(value: string): { readonly coordinate: number; readonly absolute: boolean } {
    const match = /^(\$?)([1-9]\d*)$/u.exec(value);
    if (!match) throw new Error('Malformed XLSX cell reference');
    const coordinate = Number(match[2]);
    if (coordinate > 1_048_576)
        throw new RangeError(`XLSX whole-row reference is outside 1:1048576: ${value}`);
    return { coordinate, absolute: match[1] === '$' };
}
function formatWholeRow(absolute: boolean, coordinate: number): string {
    if (coordinate < 1 || coordinate > 1_048_576)
        throw new RangeError(`XLSX whole-row coordinate is outside 1:1048576: ${coordinate}`);
    return `${absolute ? '$' : ''}${coordinate}`;
}
function parseDecoratedA1Reference(value: string): DecoratedA1Reference {
    const match = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)$/iu.exec(value);
    if (!match)
        throw new TypeError(`Invalid XLSX formula cell reference: ${value}`);
    const reference = parseXlsxCellReference(`${match[2]}${match[4]}`);
    return {
        column: reference.column,
        row: reference.row,
        absoluteColumn: match[1] === '$',
        absoluteRow: match[3] === '$',
    };
}
function formatDecoratedA1Reference(reference: DecoratedA1Reference, axis: 'row' | 'column', coordinate: number): string {
    const formatted = formatXlsxCellReference({
        column: axis === 'column' ? coordinate : reference.column,
        row: axis === 'row' ? coordinate : reference.row,
    });
    const match = /^([A-Z]+)(\d+)$/u.exec(formatted);
    if (!match) throw new Error('Malformed XLSX cell reference');
    return `${reference.absoluteColumn ? '$' : ''}${match[1]}${reference.absoluteRow ? '$' : ''}${match[2]}`;
}
function sheetQualifierMatches(value: string, targetSheetName: string | undefined): boolean {
    if (!targetSheetName || value.startsWith('['))
        return false;
    const names = value.split(':');
    return names.some((name) => sameSheetName(name, targetSheetName));
}
function a1ReferenceToken(formula: string, start: number): { readonly value: string; readonly end: number } | undefined {
    if (start > 0 && /[\p{L}\p{N}_.]/u.test(formula.charAt(start - 1)))
        return undefined;
    const match = /^\$?[A-Z]{1,3}\$?[1-9]\d*/iu.exec(formula.slice(start));
    if (!match)
        return undefined;
    const end = start + match[0].length;
    const next = formula[end];
    // Shift the receiver in A1.Name, A1.[Long Name] and A1.HasField(...).
    // A dotted sheet qualifier (A1.Data!B2) must stay intact.
    const member = next === '.' && /^\.[\p{L}_\[]/u.test(formula.slice(end))
        && !/^\.[\p{L}\p{N}_.]+(?::[\p{L}\p{N}_.]+)?!/u.test(formula.slice(end));
    if (!member && next !== undefined && /[\p{L}\p{N}_.]/u.test(next))
        return undefined;
    if (next === '!' || next === '(')
        return undefined;
    try {
        parseXlsxCellReference(match[0].replaceAll('$', ''));
    }
    catch {
        return undefined;
    }
    return { value: match[0], end };
}
function translateA1Reference(value: string, rowDelta: number, columnDelta: number): string {
    const match = /^(\$?)([A-Z]{1,3})(\$?)([1-9]\d*)$/iu.exec(value);
    if (!match) throw new Error('Malformed XLSX cell reference');
    const reference = parseXlsxCellReference(`${match[2]}${match[4]}`);
    const column = match[1] ? reference.column : reference.column + columnDelta;
    const row = match[3] ? reference.row : reference.row + rowDelta;
    try {
        const translated = formatXlsxCellReference({ column, row });
        const translatedMatch = /^([A-Z]+)(\d+)$/u.exec(translated);
        if (!translatedMatch) throw new Error('Malformed XLSX cell reference');
        return `${match[1]}${translatedMatch[1]}${match[3]}${translatedMatch[2]}`;
    }
    catch {
        return '#REF!';
    }
}
function bracketEnd(formula: string, start: number): number {
    let depth = 0;
    for (let index = start; index < formula.length; index += 1) {
        if (formula[index] === "'" && /[\[\]'#@]/u.test(formula[index+1] ?? '')) { index++; continue; }
        if (formula[index] === '[')
            depth += 1;
        else if (formula[index] === ']' && --depth === 0)
            return index + 1;
    }
    return formula.length;
}
// Three-dimensional references are positional. Plain moves can stay on
// the sheet-order fast path, while moving an endpoint across the other
// endpoint also changes OOXML formula hosts.
type SpanSheet = {
    pages?:{formulas:number};
    cells?:readonly {formula?:{text?:string}}[];
    tables?:readonly {columns:readonly {calculatedColumnFormula?:{text?:string};totalsRowFormula?:{text?:string}}[]}[];
    sparklines?:readonly {dataFormula?:string}[];
    sparklineGroups?:readonly {dateAxisFormula?:string}[];
    dataValidations?:readonly {formula1?:string;formula2?:string}[];
    conditionalFormattingRules?:readonly {formulas?:readonly string[]}[];
    drawings?:readonly {chart?:{plots?:readonly {series?:readonly object[]}[]}}[];
};
type SpanSource={worksheets:ReadonlyMap<string,SpanSheet>;workbook:{definedNames:readonly {formula:string}[]}};
const sheetSpanWorkbooks = new WeakMap<SpanSource,boolean>();
export function hasXlsxSheetSpans(ast: SpanSource) {
    const cached=sheetSpanWorkbooks.get(ast);
    if (cached!==undefined)return cached;
    const span = (value: unknown) => typeof value === 'string' && value.includes('!') && value.includes(':')
        && /(?:'(?:[^']|'')+:(?:[^']|'')+'|[\p{L}\p{N}_.]+:[\p{L}\p{N}_.]+)!/u.test(value);
    const found = ast.workbook.definedNames.some((name: {formula:string}) => span(name.formula))
        || [...ast.worksheets.values()].some(sheet =>
            (!sheet.pages || sheet.pages.formulas) && sheet.cells?.some(cell => span(cell.formula?.text))
            || sheet.tables?.some(t => t.columns.some(c => span(c.calculatedColumnFormula?.text) || span(c.totalsRowFormula?.text)))
            || sheet.sparklines?.some(line => span(line.dataFormula))
            || sheet.sparklineGroups?.some(group => span(group.dateAxisFormula))
            || sheet.dataValidations?.some(rule => span(rule.formula1) || span(rule.formula2))
            || sheet.conditionalFormattingRules?.some(rule => rule.formulas?.some(span))
            || sheet.drawings?.some(drawing => drawing.chart?.plots?.some(plot => plot.series?.some(series =>
                Object.entries<unknown>({...series}).some(([key,text]) => key.endsWith('Formula') && span(text))))));
    sheetSpanWorkbooks.set(ast, found);
    return found;
}
export function rewriteXlsxSheetReferences(entries: Map<string, Uint8Array>, oldName: string, newName: string | null, partPaths?: ReadonlySet<string>, orderChange?: OrderChange): readonly string[] {
    const changedParts: string[] = [];
    const passive=detachedFormulaParts(entries);
    for (const partPath of [...entries.keys()].sort()) {
        if (passive.has(partPath)) continue;
        if (partPaths && !partPaths.has(partPath))
            continue;
        if (!partPath.endsWith('.xml') || partPath === '[Content_Types].xml')
            continue;
        const document = readXlsxPartTree(entries, partPath);
        let changed = !partPaths && !orderChange && newName !== null &&
            renameDashboardCaption(document.children.find(node=>node.kind==='element'),oldName,newName);
        visitFormulaElements(document, (element) => {
            if (!orderChange?.move && element.name.localName==='dataRefs') changed = rewriteConsolidationSources(element,oldName,newName) || changed;
            changed = rewriteFormulaHost(element, text => rewriteXlsxFormulaSheetReference(text, oldName, newName, orderChange)) || changed;
        });
        if (!changed)
            continue;
        syncCameraReferences(entries,partPath,document);
        writeXlsxPartTree(entries, partPath, document);
        changedParts.push(partPath);
    }
    return Object.freeze(changedParts);
}
// Break Link materializes only the selected book's ordinary cell formulas.
// Keep the typed cache and style in place. Never fabricate a value for an
// absent cache or detach only one member of a shared/array formula.
function freezeLinkedCells(document: OoxmlXmlDocument, ns: string, removedIndex: number) {
    const worksheet = firstOoxmlElement(document, ns, 'worksheet');
    const data = worksheet && firstOoxmlElement(worksheet, ns, 'sheetData');
    if (!data) return false;
    let changed = false;
    const protection = firstOoxmlElement(worksheet, ns, 'sheetProtection');
    for (const row of childOoxmlElements(data, ns, 'row')) {
        for (const cell of childOoxmlElements(row, ns, 'c')) {
            const formula = firstOoxmlElement(cell, ns, 'f');
            if (!formula) continue;
            let linked = false;
            rewriteFormulaHost(formula, text => {
                rewriteXlsxFormulaExternalReferenceIndex(text, removedIndex, () => { linked = true });
                return text;
            });
            if (!linked) continue;
            const ref = getOoxmlAttribute(cell, '', 'r') ?? '';
            if (protection && ['true','1'].includes(getOoxmlAttribute(protection, '', 'sheet')??''))
                throw new Error('Cannot break links on a protected sheet: '+ref);
            if ((getOoxmlAttribute(formula, '', 't') ?? 'normal') !== 'normal' || getOoxmlAttribute(formula, '', 'ref'))
                throw new Error('Cannot break an external link inside a formula group: '+ref);
            const cache = firstOoxmlElement(cell, ns, 'v');
            const type = getOoxmlAttribute(cell, '', 't') ?? 'n';
            if (!cache || (type !== 'str' && !cache.children.some(n => (n.kind === 'text' || n.kind === 'cdata') && n.value.trim())))
                throw new Error('Missing saved value for linked formula: '+ref);
            cell.children.splice(cell.children.indexOf(formula), 1);
            changed = true;
        }
    }
    return changed;
}
export function rewriteXlsxExternalReferenceIndexes(entries: Map<string, Uint8Array>, removedOneBasedIndex: number, freeze?: {namespace:string;worksheets:ReadonlySet<string>}): readonly string[] {
    if (!Number.isSafeInteger(removedOneBasedIndex) || removedOneBasedIndex <= 0) {
        throw new TypeError(`XLSX external reference index must be positive: ${removedOneBasedIndex}`);
    }
    const changedParts: string[] = [];
    const passive=detachedFormulaParts(entries);
    for (const partPath of [...entries.keys()].sort()) {
        if (passive.has(partPath)) continue;
        if (!partPath.endsWith('.xml') || partPath === '[Content_Types].xml')
            continue;
        const document = readXlsxPartTree(entries, partPath);
        let changed = freeze?.worksheets.has(partPath) && freezeLinkedCells(document, freeze.namespace, removedOneBasedIndex);
        const unresolved = freeze ? () => {
            throw new Error('Cannot keep values for an external link outside ordinary worksheet cells: '+partPath);
        } : undefined;
        visitFormulaElements(document, (element) => {
            changed = rewriteFormulaHost(element, text => rewriteXlsxFormulaExternalReferenceIndex(text, removedOneBasedIndex, unresolved)) || changed;
        });
        if (!changed)
            continue;
        writeXlsxPartTree(entries, partPath, document);
        changedParts.push(partPath);
    }
    return Object.freeze(changedParts);
}
export function rewriteXlsxFormulaExternalReferenceIndex(formula: string, removedOneBasedIndex: number, onRemoved?:()=>void): string {
    let output = '';
    let index = 0;
    while (index < formula.length) {
        if (formula[index] === '"') {
            const end = quotedStringEnd(formula, index);
            output += formula.slice(index, end);
            index = end;
            continue;
        }
        if (formula[index] === "'") {
            const token = quotedSheetToken(formula, index);
            if (token) {
                output += rewriteExternalToken(token.value, removedOneBasedIndex, true, onRemoved);
                output += '!';
                index = token.end + 1;
                continue;
            }
        }
        if (formula[index] === '[') {
            const token = unquotedExternalToken(formula, index);
            if (token) {
                output += rewriteExternalToken(token.value, removedOneBasedIndex, false, onRemoved);
                output += '!';
                index = token.end + 1;
                continue;
            }
        }
        output += formula[index];
        index += 1;
    }
    return output;
}
function rewriteExternalToken(value: string, removedIndex: number, quoted: boolean, onRemoved?:()=>void): string {
    const match = /^\[(\d+)\](.*)$/u.exec(value);
    if (!match)
        return quoted ? quoteSheetToken(value) : value;
    const index = Number(match[1]);
    if (index === removedIndex) {
        onRemoved?.();
        return '#REF';
    }
    const rewritten = index > removedIndex ? `[${index - 1}]${match[2]}` : value;
    return quoted ? quoteSheetToken(rewritten) : rewritten;
}
function unquotedExternalToken(formula: string, start: number): { value: string; end: number } | undefined {
    const close = formula.indexOf(']', start + 1);
    if (close < 0 || !/^\d+$/u.test(formula.slice(start + 1, close)))
        return undefined;
    let index = close + 1;
    while (index < formula.length && formula[index] !== '!' && !/[+\-*/^&=<>(),;{}\s]/u.test(formula.charAt(index)))
        index += 1;
    if (formula[index] !== '!')
        return undefined;
    return { value: formula.slice(start, index), end: index };
}
export function rewriteXlsxFormulaSheetReference(formula: string, oldName: string, newName: string | null, orderChange?: OrderChange): string {
    if (!formula.includes('!')) return formula;
    let output = '';
    let index = 0;
    while (index < formula.length) {
        const character = formula[index];
        if (character === '"') {
            const end = quotedStringEnd(formula, index);
            output += formula.slice(index, end);
            index = end;
            continue;
        }
        if (character === '#') {
            // The final ! in an error literal is not a worksheet separator.
            const literal = /^#(?:DIV\/0|[A-Z][A-Z0-9_]*)!/iu.exec(formula.slice(index))?.[0];
            if (literal) {
                output += literal;
                index += literal.length;
                continue;
            }
        }
        if (character === '[') {
            const end = bracketEnd(formula, index);
            // Skip the complete external qualifier, never just the book index.
            const external = unquotedSheetToken(formula, end);
            const stop = external ? external.end + 1 : end;
            output += formula.slice(index, stop);
            index = stop;
            continue;
        }
        const quoted = character === "'" ? quotedSheetToken(formula, index) : undefined;
        const token = quoted ?? unquotedSheetToken(formula, index);
        if (token) {
            const qualifier = rewriteSheetToken(token.value, oldName, newName, Boolean(quoted), orderChange);
            const begin = token.end + 1;
            output += qualifier + '!';
            if (qualifier === '#REF') {
                const following = gridReferenceToken(formula, begin);
                const name = /^[\p{L}_\\][\p{L}\p{N}_.\\]*/u.exec(formula.slice(begin))?.[0];
                index = following?.end ?? (name ? begin + name.length : begin);
            } else {
                index = begin;
            }
            continue;
        }
        output += character;
        index += 1;
    }
    return output;
}
function rewriteSheetToken(value: string, oldName: string, newName: string | null, wasQuoted: boolean, orderChange?: OrderChange): string {
    if (value.includes('['))
        return wasQuoted ? quoteSheetToken(value) : value;
    const endpoints = value.split(':');
    if (endpoints.length > 2 || !endpoints.some((endpoint) => sameSheetName(endpoint, oldName))) {
        return wasQuoted ? quoteSheetToken(value) : value;
    }
    if (orderChange) {
        const same = wasQuoted ? quoteSheetToken(value) : value;
        if (endpoints.length === 2 && !sameSheetName(itemAt(endpoints, 0), itemAt(endpoints, 1))) {
            const match = sameSheetName(itemAt(endpoints, 0), oldName) ? 0 : 1;
            const { sheets, position, move } = orderChange;
            const first = sheets.findIndex((s) => sameSheetName(s.name, oldName));
            const other = sheets.findIndex((s) => sameSheetName(s.name, itemAt(endpoints, 1 - match)));
            if (first >= 0 && other >= 0) {
                if (move && (first < other ? position < other : position > other)) return same;
                // Delete an endpoint, or move it across its opposite endpoint.
                // Retain the remaining interval in its original direction.
                const neighbor = first + Math.sign(other - first);
                endpoints[match] = itemAt(sheets, neighbor).name;
                return quoteSheetToken(neighbor === other ? itemAt(sheets, other).name : endpoints.join(':'));
            }
        }
        if (orderChange.move) return same;
    }
    if (newName === null)
        return '#REF';
    const rewritten = endpoints.map((endpoint) => sameSheetName(endpoint, oldName) ? newName : endpoint).join(':');
    return quoteSheetToken(rewritten);
}
function sameSheetName(left: string, right: string): boolean {
    return left.toLocaleLowerCase('und') === right.toLocaleLowerCase('und');
}
function quoteSheetToken(value: string): string {
    return `'${value.replaceAll("'", "''")}'`;
}
function quotedStringEnd(formula: string, start: number): number {
    let index = start + 1;
    while (index < formula.length) {
        if (formula[index] !== '"') {
            index += 1;
            continue;
        }
        if (formula[index + 1] === '"') {
            index += 2;
            continue;
        }
        return index + 1;
    }
    return formula.length;
}
function quotedSheetToken(formula: string, start: number): { value: string; end: number } | undefined {
    let value = '';
    let index = start + 1;
    while (index < formula.length) {
        if (formula[index] !== "'") {
            value += formula[index];
            index += 1;
            continue;
        }
        if (formula[index + 1] === "'") {
            value += "'";
            index += 2;
            continue;
        }
        return formula[index + 1] === '!' ? { value, end: index + 1 } : undefined;
    }
    return undefined;
}
function unquotedSheetToken(formula: string, start: number): { value: string; end: number } | undefined {
    if (!isUnquotedSheetStart(formula[start]))
        return undefined;
    let index = start + 1;
    while (index < formula.length && isUnquotedSheetCharacter(formula[index]))
        index += 1;
    if (formula[index] !== '!')
        return undefined;
    return { value: formula.slice(start, index), end: index };
}
function isUnquotedSheetStart(value: string | undefined): boolean {
    return value !== undefined && /[\p{L}\p{N}_\\]/u.test(value);
}
function isUnquotedSheetCharacter(value: string | undefined): boolean {
    return value !== undefined && /[\p{L}\p{N}_.\\:]/u.test(value);
}
export function rewriteFormulaTextNodes(nodes: readonly OoxmlXmlNode[], oldName: string, newName: string | null): void {
    for (const node of nodes) {
        if (node.kind === 'text' || node.kind === 'cdata') {
            node.value = rewriteXlsxFormulaSheetReference(node.value, oldName, newName);
        }
    }
}
