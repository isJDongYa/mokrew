// @ts-nocheck
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { evaluateXlsxDataValidation, rangeContains, validationList } from '../spreadsheet/dataSemantics.js';
import { subtractXlsxRectangle } from '../spreadsheet/rangeMoveRules.js';
import { xlsxRangeMoveBounds } from '../spreadsheet/rangeMove.js';
import { sparseXlsxRangeCopyCells } from '../spreadsheet/rangeCopy.js';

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

function validationVerdict(proposed,values,rule,sheetId,cell) {
  return proposed === undefined ? { reason: 'invalid-input' }
    : evaluateXlsxDataValidation(rule, proposed, ruleContext(values, rule, sheetId, cell));
}

// Report the current AST value, including advisory rules. Do not simulate a
// write, use a live RTD projection, or expose validation prompt text.
export function currentValidationVerdicts(ast,sheetId,cell,environment) {
  const rules=applicable(ast.worksheets.get(sheetId),cell);
  if (!rules.length) return [];
  const values=calculation(ast,{formulaEnvironment:environment});
  const proposed=scalar(values.readAt(sheetId,cell));
  return rules.map(rule=>{
    const verdict=validationVerdict(proposed,values,rule,sheetId,cell);
    return {rule, verdict:unavailable.has(verdict.reason) ? 'unavailable' : verdict.valid ? 'valid' : 'invalid',
      reason:verdict.reason, enforced:!!rule.showErrorMessage};
  });
}

export function inspectXlsxDataValidationInputs(ast, mutations, options) {
  let values;
  const issues = [];
  for (const { sheet: identifier, cell, originalRules } of mutations) {
    const sheet = ast.workbook.sheets.find(item => item.id === identifier || item.name === identifier);
    if (!sheet) continue;
    const rules = (originalRules ?? applicable(ast.worksheets.get(sheet.id), cell)).filter(rule => rule.showErrorMessage);
    if (!rules.length) continue;
    values ??= calculation(ast, options);
    const proposed = scalar(values.readAt(sheet.id, cell));
    for (const rule of rules) {
      const verdict = validationVerdict(proposed,values,rule,sheet.id,cell);
      if (verdict.valid || unavailable.has(verdict.reason)) continue;
      issues.push(Object.freeze({
        cell, sheetId: sheet.id, ruleId: rule.id, severity: rule.errorStyle,
        title: rule.errorTitle, message: rule.error, reason: verdict.reason,
      }));
    }
  }
  return Object.freeze(issues);
}

export function xlsxTransferValidationTargets(ast, command) {
  if (!['sheet.moveRange','sheet.copyRange','sheet.moveCell','sheet.copyCell'].includes(command.kind)
      || ['formats','validation','column-widths'].includes(command.paste)) return [];
  const sheet = ast.worksheets.get(command.destinationSheetId);
  if (!sheet?.dataValidations.some(rule => rule.showErrorMessage)) return [];
  const result = [];
  const check = cell => {
    const originalRules = applicable(sheet,cell).filter(rule => rule.showErrorMessage);
    if (originalRules.length) result.push({ sheet:sheet.id, cell, originalRules });
  };
  if (command.kind === 'sheet.moveCell' || command.kind === 'sheet.copyCell') check(command.destinationCell);
  else {
    const transfer = xlsxRangeMoveBounds(command);
    const {source,destination,sourceSheetId,axis} = transfer;
    if (axis) {
      const origin = ast.worksheets.get(sourceSheetId);
      for (const cell of sparseXlsxRangeCopyCells(origin,sheet,transfer,false)) check(formatXlsxCellReference({
        row:cell.row+destination.start.row-source.start.row,column:cell.column+destination.start.column-source.start.column,
      }));
    } else {
      for (let row = destination.start.row; row <= destination.end.row; row++) {
        for (let column = destination.start.column; column <= destination.end.column; column++) check(formatXlsxCellReference({row,column}));
      }
    }
  }
  return result;
}

export function readXlsxValidationOptions(ast, request, options) {
  const sheet = ast.worksheets.get(request.sheet);
  if (typeof request.sourcePreview==='string') {
    const source=request.sourcePreview;
    if (!sheet || !source || source.length>8192) throw new RangeError('Invalid list source');
    parseXlsxCellReference(request.cell);
    const result=calculation(ast,options).evaluateAt(sheet.id,request.cell,source);
    if (!result || result.kind==='error') return {issue:result?.code??'#REF!'};
    const values=resultList(result);
    return {total:values.length,options:values.slice(0,5)};
  }
  if (typeof request.splitValidationId==='string') {
    const rule=applicable(sheet,request.cell).find(item=>item.id===request.splitValidationId);
    if (!rule) throw new Error('Validation target has changed');
    const remove=parseXlsxCellRangeReference(request.cell);
    const areas=rule.ranges.map(parseXlsxCellRangeReference);
    const keep=areas.flatMap(area=>subtractXlsxRectangle(area,remove));
    if (!keep.length) return {};
    const ranges=keep.map(({start,end})=>{
      const a=formatXlsxCellReference(start),b=formatXlsxCellReference(end);
      return a===b?a:a+':'+b;
    });
    // A relative rule is evaluated from the first cell in sqref, including after splitting it.
    const shift=(formula,start)=>formula===undefined?undefined:translateXlsxFormulaA1References(
      formula,start.row-areas[0].start.row,start.column-areas[0].start.column);
    const formulas=start=>({formula1:shift(rule.formula1,start),formula2:shift(rule.formula2,start)});
    const {source,type,allowBlank,showDropDown,showInputMessage,showErrorMessage,errorStyle,operator,
      promptTitle,prompt,errorTitle,error,imeMode,referenceState,listText}=rule;
    return {anchor:formulas(remove.start),remaining:{kind:'sheet.setDataValidation',sheetId:request.sheet,validationId:rule.id,
      ranges,source,type,allowBlank,showDropDown,showInputMessage,showErrorMessage,errorStyle,operator,
      promptTitle,prompt,errorTitle,error,imeMode,referenceState,listText,...formulas(keep[0].start)}};
  }
  const rule = applicable(sheet, request.cell).find(rule => rule.type === 'list' && !rule.showDropDown);
  if (!rule) return { options: [], total: 0 };
  const offset = Number.isSafeInteger(request.offset) && request.offset >= 0 ? request.offset : 0;
  const count = Number.isSafeInteger(request.count) && request.count > 0 ? Math.min(200, request.count) : 35;
  const values = calculation(ast, options);
  const choices = validationList(rule, ruleContext(values, rule, sheet.id, request.cell)) ?? [];
  return { options: choices.slice(offset, offset + count), total: choices.length };
}
