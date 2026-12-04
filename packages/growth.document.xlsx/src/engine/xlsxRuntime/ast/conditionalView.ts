// @ts-nocheck
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { applyConditionalFormattingToCells } from '../preview/spreadsheet.js';

export function projectXlsxConditionalRows(ast, worksheet, rows) {
  if (!worksheet || worksheet.opaqueSource) return rows;
  const rules = worksheet.conditionalFormattingRules;
  if (!rules.length && !rows.some(row => row.cells.some(cell => cell.conditionalFormatting))) return rows;
  const projected = rows.map(row => ({ ...row, cells: row.cells.map(({ conditionalFormatting, ...cell }) => cell) }));
  let calculation;
  const anchors = new Map(rules.map(rule => [rule.id, parseXlsxCellRangeReference(rule.ranges[0]).start]));
  const formula = (rule, cell, expression) => {
    if (typeof expression !== 'string') return undefined;
    calculation ??= calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, { references: [] });
    const anchor = anchors.get(rule.id);
    const translated = translateXlsxFormulaA1References(expression, cell.row - anchor.row, cell.column - anchor.column);
    const value = calculation.evaluateAt(worksheet.id, cell.ref, translated);
    if (value.kind === 'boolean' || value.kind === 'number' || value.kind === 'text') return value.value;
    return undefined;
  };
  applyConditionalFormattingToCells(projected, rules, formula);
  return projected;
}
