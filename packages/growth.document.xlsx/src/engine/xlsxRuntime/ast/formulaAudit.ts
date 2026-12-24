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
import type {DocumentFields} from '@mokrew/contracts/document-engine';
import type {ReferenceArea} from '../spreadsheet/formulaAreas.js';
import type { CalculationContext, SpreadsheetReadView, ToolCell } from '../spreadsheet/spreadsheetTypes.js';
import { formulaRestricted } from './protectionView.js';
import { calculateXlsxModel, formulaText } from '../spreadsheet/formulaCalculation.js';
import { collectXlsxReferenceAreas, createXlsxReferenceContext, resolveXlsxName } from '../spreadsheet/formulaAreas.js';
import { inspectXlsxFormula, xlsxFormulaDiagnostic } from '../spreadsheet/formulaLanguage.js';
import { readXlsxCellFormulaSyntax } from './formulaSyntax.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';

import { formulaReferenceFindings } from './referenceOwners.js';

type Target = ReferenceArea & {error?:string;name:string;visible:boolean;start:string;end:string};
const graphs = new WeakMap<SpreadsheetReadView,ReturnType<typeof calculateXlsxModel>>();

export function readXlsxFormulaAudit(ast: SpreadsheetReadView, request: DocumentFields, formulaEnvironment: CalculationContext) {
    const allSheets = ast.workbook.sheets;
    const describe = (area: ReferenceArea, extra: {error?:string} = {}):Target => {
        const sheet = allSheets.find((sheet) => sheet.id === area.sheetId);
        return { ...area, ...extra, name: sheet?.name ?? area.sheetId,
            visible: sheet?.state !== 'hidden' && sheet?.state !== 'veryHidden',
            start: formatXlsxCellReference({ row: area.top, column: area.left }), end: formatXlsxCellReference({ row: area.bottom, column: area.right }) };
    };
    if (request.direction === 'errors') {
        const problems: Target[] = [];
        for (const sheet of allSheets) for (const item of ast.worksheets.get(sheet.id)?.cells ?? []) {
            if (!item.formula || item.content?.kind !== 'error') continue;
            problems.push(describe({ sheetId: sheet.id, top: item.row, bottom: item.row, left: item.column, right: item.column }, { error: item.content.code }));
        }
        return { targets: problems, referenceIssues: [...formulaReferenceFindings(ast)] };
    }
    if (typeof request.name === 'string') return readDefinedNameAudit(ast, request.name, request, describe);
    if (typeof request.sheet!=='string') throw new Error('找不到工作表');
    const worksheet = ast.worksheets.get(request.sheet);
    if (!worksheet || worksheet.opaqueSource) throw new Error('找不到工作表');
    const point = parseXlsxCellReference(String(request.cell ?? '').replaceAll('$', ''));
    const cell = formatXlsxCellReference(point);
    if(formulaRestricted(worksheet,cell))return {targets:[],restricted:true};
    const key = request.sheet + '!' + cell;
    let graph = graphs.get(ast);
    if (!graph) {
        graph = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, { references: [] });
        graphs.set(ast, graph);
    }
    if (request.direction === 'dependents') {
        return { targets: graph.dependents(request.sheet, cell).map((dependent) => {
            const split = dependent.lastIndexOf('!');
            const { row, column } = parseXlsxCellReference(dependent.slice(split + 1));
            return describe({ sheetId: dependent.slice(0, split), top: row, bottom: row, left: column, right: column });
        }) };
    }
    const source = worksheet.cells.find((item) => item.reference === cell && item.formula);
    const formula = source ? formulaText(source) : undefined;
    const { syntax, issue } = !source || formula === undefined ? {} : readXlsxCellFormulaSyntax(source, formula);
    const diagnostic = graph.diagnostics.find((item) => item.sheetId === request.sheet && item.cell === cell);
    const spill = source?.formula?.kind === 'dynamicArray' || source?.formula?.kind === 'array'
        ? readSpillAudit(ast, request.sheet, source, source.formula, formulaEnvironment) : undefined;
    return { targets: (graph.dependencyAreas.get(key) ?? []).map((area) => describe(area)),
        ...(source ? { source: { kind: 'cell', id: source.id, sheetId: request.sheet, cell, partPath: worksheet.partPath } } : {}),
        ...(spill ? { spill } : {}),
        ...(formula === undefined ? {} : { formula, ...(diagnostic || issue
            ? { diagnostic: { ...diagnostic, ...issue } } : { syntax }) }) };
}

function readSpillAudit(ast: SpreadsheetReadView, sheetId: string, source: ToolCell,
    formula:Extract<ToolCell['formula'],{kind:'dynamicArray'|'array'}>, formulaEnvironment: CalculationContext) {
    const anchor = source.reference;
    const sourceRange = formula.range.reference;
    const calculation = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings,
        { references: [[sheetId, anchor]], skipDataTables: true, preserveUnavailable: true, formulaEnvironment });
    const proposed = calculation.spillSources.get(sheetId + '!' + anchor);
    if (!proposed && formula.kind === 'array') return undefined;
    return { sheetId, anchor, sourceRange, cachedBlocked: source.content?.kind === 'error' && source.content.code === '#SPILL!', ...(proposed ? { proposed } : {}) };
}

function readDefinedNameAudit(ast: SpreadsheetReadView, rawName:string, request: DocumentFields, describe: (area:ReferenceArea) => Target) {
    const sheets = ast.workbook.sheets.flatMap((sheet) => {
        const model = ast.worksheets.get(sheet.id);
        return model && !model.opaqueSource ? [{ sheet, model }] : [];
    });
    const current = request.sheet === undefined ? sheets[0] : sheets.find((item) => item.sheet.id === request.sheet);
    if (!current) throw new Error('找不到工作表');
    const context = createXlsxReferenceContext({definedNames: ast.workbook.definedNames}, sheets);
    const name = rawName.toLocaleLowerCase('und');
    const definition = request.scope === 'workbook' || request.scope === undefined && request.sheet === undefined
        ? context.names.get('!' + name)
        : resolveXlsxName({ name, ...(request.scope === 'sheet' ? { sheet: current.sheet.name } : {}) }, current, context)?.definition;
    if (!definition) throw new Error('找不到定义的名称');
    const { formula, scope, id } = definition;
    const source = { kind: 'defined-name', id, name: definition.name, scope, partPath: ast.workbook.partPath };
    let syntax: ReturnType<typeof inspectXlsxFormula>;
    try { syntax = inspectXlsxFormula(formula); } catch (error) {
        return { source, formula, diagnostic: { kind: 'parse-error', ...xlsxFormulaDiagnostic(formula,error) }, targets: [] };
    }
    const cell = request.cell ? parseXlsxCellReference(String(request.cell).replaceAll('$', '')) : undefined;
    const targets = collectXlsxReferenceAreas(syntax.expression, current, cell, context).map(area => describe(area));
    return { source, formula, syntax, targets };
}
