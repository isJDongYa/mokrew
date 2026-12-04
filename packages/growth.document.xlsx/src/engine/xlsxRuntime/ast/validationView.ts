// @ts-nocheck
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { evaluateXlsxDataValidation, rangeContains, validationList } from '../spreadsheet/dataSemantics.js';

const unavailable = new Set(['list-source-unavailable', 'formula-not-calculated', 'constraint-unavailable']);

function applicable(sheet, cell) {
  const coordinate = parseXlsxCellReference(cell);
  return (sheet?.dataValidations ?? []).filter(rule => rule.ranges.some(range => rangeContains(range, coordinate)));
}

function scalar(value) {
  return value?.kind === 'blank' ? null : value?.kind === 'error' ? undefined : value?.value;
}

function resultList(result) {
  if (!result || result.kind === 'error') return undefined;
  const values = result.kind === 'array' ? result.rows.flat() : result.kind === 'sparse' ? result.values : [result];
  return values.map(scalar).filter(value => value !== undefined && value !== null && value !== '');
}

function ruleContext(calculation, rule, sheetId, cell) {
  const anchor = parseXlsxCellRangeReference(rule.ranges[0]).start;
  const { row, column } = parseXlsxCellReference(cell);
  const evaluate = expression => calculation.evaluateAt(sheetId, cell,
    translateXlsxFormulaA1References(expression, row - anchor.row, column - anchor.column));
  return { evaluateFormula: expression => {
      const result = evaluate(expression);
      if (rule.type !== 'custom') return scalar(result) ?? undefined;
      if (result.kind === 'error' && ['#CALC!', '#NAME?', '#BLOCKED!'].includes(result.code)) return undefined;
      return (result.kind === 'number' || result.kind === 'boolean') && Boolean(result.value);
    },
    resolveList: expression => resultList(evaluate(expression)) };
}

function calculation(ast, options) {
  return calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, { ...options, references: [] });
}

export function inspectXlsxDataValidationInputs(ast, mutations, options) {
  let values;
  const issues = [];
  for (const { sheet: identifier, cell } of mutations) {
    const sheet = ast.workbook.sheets.find(item => item.id === identifier || item.name === identifier);
    const rules = applicable(ast.worksheets.get(sheet?.id), cell).filter(rule => rule.showErrorMessage);
    if (!rules.length) continue;
    values ??= calculation(ast, options);
    const proposed = scalar(values.readAt(sheet.id, cell));
    for (const rule of rules) {
      const verdict = proposed === undefined ? { reason: 'invalid-input' }
        : evaluateXlsxDataValidation(rule, proposed, ruleContext(values, rule, sheet.id, cell));
      if (verdict.valid || unavailable.has(verdict.reason)) continue;
      issues.push(Object.freeze({
        cell, sheetId: sheet.id, ruleId: rule.id, severity: rule.errorStyle,
        title: rule.errorTitle, message: rule.error, reason: verdict.reason,
      }));
    }
  }
  return Object.freeze(issues);
}

export function readXlsxValidationOptions(ast, request, options) {
  const sheet = ast.worksheets.get(request.sheet);
  const rule = applicable(sheet, request.cell).find(rule => rule.type === 'list' && !rule.showDropDown);
  if (!rule) return { options: [], total: 0 };
  const offset = Number.isSafeInteger(request.offset) && request.offset >= 0 ? request.offset : 0;
  const count = Number.isSafeInteger(request.count) && request.count > 0 ? Math.min(200, request.count) : 35;
  const values = calculation(ast, options);
  const choices = validationList(rule, ruleContext(values, rule, sheet.id, request.cell)) ?? [];
  return { options: choices.slice(offset, offset + count), total: choices.length };
}
