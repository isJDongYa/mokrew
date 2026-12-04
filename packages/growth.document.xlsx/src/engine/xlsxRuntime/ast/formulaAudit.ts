// @ts-nocheck
import { calculateXlsxModel, formulaText } from '../spreadsheet/formulaCalculation.js';
import { inspectXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { formatXlsxCellReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';

const graphs = new WeakMap();

export function readXlsxFormulaAudit(ast, request) {
    const worksheet = ast.worksheets.get(request.sheet);
    if (!worksheet || worksheet.opaqueSource) throw new Error('找不到工作表');
    const point = parseXlsxCellReference(String(request.cell ?? '').replaceAll('$', ''));
    const cell = formatXlsxCellReference(point);
    const key = request.sheet + '!' + cell;
    const allSheets = ast.workbook.sheets;
    const describe = (area, extra = {}) => {
        const sheet = allSheets.find(sheet => sheet.id === area.sheetId);
        return { ...area, ...extra, name: sheet?.name ?? area.sheetId,
            visible: sheet?.state !== 'hidden' && sheet?.state !== 'veryHidden',
            start: formatXlsxCellReference({ row: area.top, column: area.left }), end: formatXlsxCellReference({ row: area.bottom, column: area.right }) };
    };
    if (request.direction === 'errors') {
        const problems = [];
        for (const sheet of allSheets) for (const item of ast.worksheets.get(sheet.id)?.cells ?? []) {
            if (!item.formula || item.content?.kind !== 'error') continue;
            problems.push(describe({ sheetId: sheet.id, top: item.row, bottom: item.row, left: item.column, right: item.column }, { error: item.content.code }));
        }
        return { targets: problems };
    }
    let graph = graphs.get(ast);
    if (!graph) {
        graph = calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, { references: [] });
        graphs.set(ast, graph);
    }
    if (request.direction === 'dependents') {
        return { targets: graph.dependents(request.sheet, cell).map(dependent => {
            const split = dependent.lastIndexOf('!');
            const { row, column } = parseXlsxCellReference(dependent.slice(split + 1));
            return describe({ sheetId: dependent.slice(0, split), top: row, bottom: row, left: column, right: column });
        }) };
    }
    const source = worksheet.cells.find(item => item.reference === cell && item.formula);
    const formula = source ? formulaText(source) : undefined;
    const diagnostic = graph.diagnostics.find(item => item.sheetId === request.sheet && item.cell === cell);
    return { targets: (graph.dependencyAreas.get(key) ?? []).map(area => describe(area)),
        ...(formula === undefined ? {} : { formula, ...(diagnostic ? { diagnostic } : { syntax: inspectXlsxFormula(formula) }) }) };
}
