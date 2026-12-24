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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import type { FormulaExpression } from './spreadsheetTypes.js';
import type { XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { MAX_XLSX_COLUMN, MAX_XLSX_ROW, parseXlsxCellRangeReference, parseXlsxCellReference } from './cellReference.js';
import { parseXlsxFormula, visitXlsxFormula } from './formulaLanguage.js';

export type ReferenceArea = { sheetId: string; top: number; bottom: number; left: number; right: number };
export type ReferenceTable = { range: string; displayName: string; headerRowCount: number; totalsRowCount: number;
    columns: readonly { name: string }[] };
export type ReferenceSheet = { sheet: { id: string; name: string }; model: {
    tables?: readonly ReferenceTable[]; cells: readonly { row: number; column: number }[];
} };
type Name = { id: string; name: string; formula: string; scope: { kind: string; sheetId?: string } };
type TableBinding<S> = { item: S; model: ReferenceTable; range: ReturnType<typeof parseXlsxCellRangeReference> };
type Context<S extends ReferenceSheet> = ReturnType<typeof createXlsxReferenceContext<S>>;
export type ReferenceResult = string | (ReferenceArea[] & { kind?: undefined }) | { kind: 'error'; code: string } | undefined;
type Call = Extract<FormulaExpression, {kind: 'call' | 'spill'}>;
const fold = (value: string) => value.toLocaleLowerCase('und');
export const lexicalXlsxName = (name: string) => fold(name.replace(/^_xlpm\./iu, ''));
export function xlsxParameterName(value: {kind:string; sheet?:string; workbook?:number | string; name?:string}) {
    if (value.kind !== 'name' || !value.name || value.sheet !== undefined || value.workbook !== undefined) return undefined;
    const name = lexicalXlsxName(value.name);
    return ['r','c'].includes(name) ? undefined : name;
}

const a1 = (value: string) => parseXlsxCellReference(value.replaceAll('$', ''));
const keyForName = (scope: string | undefined, name: string) => (scope ?? '') + '!' + fold(name);

export function createXlsxReferenceContext<S extends ReferenceSheet>(workbook: { definedNames?: readonly Name[]; sheets?: readonly {id:string}[] }, sheets: readonly S[]) {
    const byName = new Map(sheets.map(item => [fold(item.sheet.name), item]));
    const byTable = new Map<string, TableBinding<S>>();
    const tablesBySheet = new Map<string, TableBinding<S>[]>();
    for (const item of sheets) {
        const tables = (item.model.tables ?? []).map(model => ({ item, model, range: parseXlsxCellRangeReference(model.range) }));
        tablesBySheet.set(item.sheet.id, tables);
        for (const table of tables) byTable.set(fold(table.model.displayName), table);
    }
    const names = new Map((workbook.definedNames ?? []).map(name => [keyForName(name.scope.sheetId, name.name), name]));
    return { sheets, byName, byTable, tablesBySheet, names, nameExpressions: new Map<string, FormulaExpression | undefined>() };
}

export function resolveXlsxName<S extends ReferenceSheet>(node: { name: string; sheet?: string }, current: S, context: Context<S>) {
    const target = node.sheet === undefined ? current : context.byName.get(fold(node.sheet));
    if (!target) return;
    const local = context.names.get(keyForName(target.sheet.id, node.name));
    const definition = local ?? (node.sheet === undefined ? context.names.get(keyForName(undefined, node.name)) : undefined);
    if (!definition) return;
    if (!context.nameExpressions.has(definition.id)) {
        let expression: FormulaExpression | undefined;
        try { expression = parseXlsxFormula(definition.formula); } catch { /* The authored definition can be unsupported. */ }
        context.nameExpressions.set(definition.id, expression);
    }
    return { definition, target, expression: context.nameExpressions.get(definition.id) };
}

function rectangle(item: ReferenceSheet, first: XlsxCellReference, last = first) {
    return { sheetId: item.sheet.id,
        left: Math.min(first.column, last.column), right: Math.max(first.column, last.column),
        top: Math.min(first.row, last.row), bottom: Math.max(first.row, last.row) };
}

export function xlsxAreaContains(area: ReferenceArea, row: number, column: number) {
    return row >= area.top && row <= area.bottom && column >= area.left && column <= area.right;
}

export function xlsxAreaSize(area: ReferenceArea) {
    return (area.right - area.left + 1) * (area.bottom - area.top + 1);
}

function sheetRange<S extends ReferenceSheet>(node: FormulaExpression, current: S, context: Context<S>) {
    const first = node.sheet === undefined ? current : context.byName.get(fold(node.sheet));
    if (!first) return [];
    if (node.sheetEnd === undefined) return [first];
    const last = context.byName.get(fold(node.sheetEnd));
    if (!last) return [];
    const positions = [context.sheets.indexOf(first), context.sheets.indexOf(last)];
    return context.sheets.slice(Math.min(...positions), Math.max(...positions) + 1);
}

function structuredAreas<S extends ReferenceSheet>(node: Extract<FormulaExpression, {kind:'structured'}>, current: S, cell: XlsxCellReference | undefined, context: Context<S>) {
    const table = node.table === undefined
        ? context.tablesBySheet.get(current.sheet.id)?.find(({ range }) => cell
            && cell.row >= range.start.row && cell.row <= range.end.row && cell.column >= range.start.column && cell.column <= range.end.column)
        : context.byTable.get(fold(node.table));
    if (!table) return '#NAME?';
    const { selector } = node;
    const { range, model, item } = table;
    const columnIndex = (name: string) => model.columns.findIndex(column => fold(column.name) === fold(name));
    const firstColumn = selector.firstColumn === undefined ? 0 : columnIndex(selector.firstColumn);
    const lastColumn = selector.lastColumn === undefined ? (selector.firstColumn === undefined ? model.columns.length - 1 : firstColumn) : columnIndex(selector.lastColumn);
    if (firstColumn < 0 || lastColumn < 0) return '#REF!';
    const dataStart = range.start.row + model.headerRowCount;
    const dataEnd = range.end.row - model.totalsRowCount;
    let start = range.start.row;
    let end = range.end.row;
    if (!selector.sections.includes('all')) {
        if (selector.sections.includes('thisRow')) {
            if (!cell || cell.row < dataStart || cell.row > dataEnd) return '#VALUE!';
            start = end = cell.row;
        } else {
            if (!selector.sections.includes('headers')) start = selector.sections.includes('totals') && !selector.sections.includes('data') ? dataEnd + 1 : dataStart;
            if (!selector.sections.includes('totals')) end = selector.sections.includes('headers') && !selector.sections.includes('data') ? dataStart - 1 : dataEnd;
        }
    }
    if (start > end) return '#REF!';
    return [rectangle(item, { row: start, column: range.start.column + firstColumn }, { row: end, column: range.start.column + lastColumn })];
}

// Reference-valued formulas use rectangles, so entire rows and columns never allocate a cell per address.
export function resolveXlsxReference<S extends ReferenceSheet>(node: FormulaExpression, current: S, cell: XlsxCellReference | undefined,
    context: Context<S>, names = new Set<string>(),
    resolveCall?: (node: Call, sheet: S, cell: XlsxCellReference | undefined, names: Set<string>) => ReferenceResult): ReferenceResult {
    if (node.workbook !== undefined) return '#BLOCKED!';
    if (node.kind === 'group') return resolveXlsxReference(node.expression, current, cell, context, names, resolveCall);
    if (node.kind === 'call' || node.kind === 'spill') return resolveCall?.(node, current, cell, names);
    if (node.kind === 'error' && node.code === '#REF!') return '#REF!';
    if (node.kind === 'structured') return structuredAreas(node, current, cell, context);
    if (node.kind === 'name') {
        const scoped = resolveXlsxName(node, current, context);
        if (!scoped?.expression) return;
        if (names.has(scoped.definition.id)) return '#NUM!';
        names.add(scoped.definition.id);
        const result = resolveXlsxReference(scoped.expression, scoped.target, cell, context, names, resolveCall);
        names.delete(scoped.definition.id);
        return result;
    }
    if (node.kind === 'reference' || node.kind === 'axisRange') {
        const sheets = sheetRange(node, current, context);
        if (!sheets.length) return '#REF!';
        if (node.kind === 'reference') return sheets.map(item => rectangle(item, a1(node.reference)));
        const row = (value: string) => Number(value.replace('$', ''));
        const column = (value: string) => a1(value + '1').column;
        const first = node.axis === 'row' ? { row: row(node.first), column: 1 } : { row: 1, column: column(node.first) };
        const last = node.axis === 'row' ? { row: row(node.last), column: MAX_XLSX_COLUMN }
            : { row: MAX_XLSX_ROW, column: column(node.last) };
        return sheets.map(item => rectangle(item, first, last));
    }
    if (node.kind !== 'range' && node.kind !== 'union' && node.kind !== 'intersection') return;
    const start = node.kind === 'range' ? node.start : node.left;
    const end = node.kind === 'range' ? node.end : node.right;
    const inherited = node.kind === 'range' && start.kind === 'reference' && end.kind === 'reference' && end.sheet === undefined
        ? omitUndefined({ ...end, sheet: start.sheet, sheetEnd: start.sheetEnd, workbook: start.workbook }) : end;
    const left = resolveXlsxReference(start, current, cell, context, names, resolveCall);
    const right = resolveXlsxReference(inherited, current, cell, context, names, resolveCall);
    if (typeof left === 'string' || left?.kind === 'error') return left;
    if (typeof right === 'string' || right?.kind === 'error') return right;
    if (!left || !right) return undefined;
    if (node.kind === 'union') return [...left, ...right];
    const areas: { sheetId: string; top: number; left: number; bottom: number; right: number; }[] = [];
    for (const a of left) for (const b of right) {
        if (a.sheetId !== b.sheetId) continue;
        const minimum = node.kind === 'range' ? Math.min : Math.max;
        const maximum = node.kind === 'range' ? Math.max : Math.min;
        const area = { sheetId: a.sheetId, top: minimum(a.top, b.top), left: minimum(a.left, b.left),
            bottom: maximum(a.bottom, b.bottom), right: maximum(a.right, b.right) };
        if (area.top <= area.bottom && area.left <= area.right) areas.push(area);
    }
    if (!areas.length) return node.kind === 'intersection' ? '#NULL!' : '#VALUE!';
    return areas;
}

export function alignXlsxCriteriaArea(area: ReferenceArea, criteria: ReferenceArea) {
    const right = area.left + criteria.right - criteria.left;
    const bottom = area.top + criteria.bottom - criteria.top;
    return right <= MAX_XLSX_COLUMN && bottom <= MAX_XLSX_ROW ? { ...area, right, bottom } : undefined;
}

export function collectXlsxReferenceAreas<S extends ReferenceSheet>(ast: FormulaExpression, current: S, cell: XlsxCellReference | undefined, context: Context<S>, onVolatile?: (name: string) => void) {
    const areas: ReferenceArea[] = [];
    const names = new Set<string>();
    function collect(expression: FormulaExpression, sheet: S, locals = new Set<string>()) {
        visitXlsxFormula(expression, node => {
            if (node.kind === 'name' && node.sheet === undefined && locals.has(lexicalXlsxName(node.name))) return false;
            if (node.kind === 'call' && (node.name === 'LET' || node.name === 'LAMBDA')) {
                const bindings = new Set(locals);
                const last = node.arguments.length - 1;
                if (last < 0) return false;
                if (node.name === 'LET') {
                    for (let index = 0; index + 1 < last; index += 2) {
                        const name = itemAt(node.arguments, index);
                        const value = itemAt(node.arguments, index+1);
                        collect(value,sheet,bindings);
                        if (name.kind === 'name') bindings.add(lexicalXlsxName(name.name));
                    }
                } else {
                    for (const param of node.arguments.slice(0,last)) if (param.kind === 'name') bindings.add(lexicalXlsxName(param.name));
                }
                collect(itemAt(node.arguments, last),sheet,bindings);
                return false;
            }
            if (node.kind === 'call' && (['OFFSET', 'INDIRECT', 'INFO', 'GETPIVOTDATA'].includes(node.name)
                || node.name === 'CELL' && (!node.arguments[1] || node.arguments[1].kind === 'missing'))) onVolatile?.(node.name);
            // P1 §18.17.7.308 aligns the first cell of SUMIFS sum-range
            // with the criteria rectangle, just as SUMIF does.
            const sumifs = node.kind === 'call' && node.name === 'SUMIFS' && node.arguments.length >= 3;
            if (sumifs || node.kind === 'call' && ['SUMIF', 'AVERAGEIF'].includes(node.name) && node.arguments.length === 3) {
                const filters = resolveXlsxReference(itemAt(node.arguments, sumifs ? 1 : 0), sheet, cell, context);
                const results = resolveXlsxReference(itemAt(node.arguments, sumifs ? 0 : 2), sheet, cell, context);
                if (isList(filters) && filters.length === 1 && isList(results) && results.length === 1) {
                    const aligned = alignXlsxCriteriaArea(itemAt(results, 0), itemAt(filters, 0));
                    if (aligned) {
                        areas.push(itemAt(filters, 0), aligned);
                        if (sumifs) for (const arg of node.arguments.slice(2)) collect(arg, sheet, locals);
                        else collect(itemAt(node.arguments, 1), sheet, locals);
                        return false;
                    }
                }
            }
            const references = resolveXlsxReference(node, sheet, cell, context);
            if (isList(references)) { areas.push(...references); return false; }
            if (node.kind === 'name') {
                const scoped = resolveXlsxName(node, sheet, context);
                if (scoped?.expression && !names.has(scoped.definition.id)) {
                    names.add(scoped.definition.id);
                    collect(scoped.expression, scoped.target, locals);
                    names.delete(scoped.definition.id);
                }
            }
            return references === undefined;
        });
    }
    collect(ast, current);
    return areas;
}
