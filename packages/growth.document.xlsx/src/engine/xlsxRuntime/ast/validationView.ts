import type { SpreadsheetEdit, SpreadsheetReadView, SpreadsheetSnapshot, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { duplicateValidation, duplicateExpression } from './duplicateRules.js';
import { assertXlsxPasteValues } from './foreignClipboard.js';
import { xlsxThreadPlaceholderId } from '../spreadsheet/comments.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { evaluateXlsxDataValidation, rangeContains, validationList } from '../spreadsheet/dataSemantics.js';
import { subtractXlsxRectangle } from '../spreadsheet/rangeMoveRules.js';
import { xlsxRangeMoveBounds, sparseXlsxRangeCells } from '../spreadsheet/rangeMove.js';

const unavailable = new Set(['list-source-unavailable', 'formula-not-calculated', 'constraint-unavailable']);

// A relative validation formula is based at the first cell of the original sqref.
function validationFormulasAt(rule: Record<string, any>, origin: Record<string, any>, start: XlsxCellReference) {
  const formulas: Record<string, any> = {};
  for (const key of ['formula1', 'formula2']) {
    if (rule[key] !== undefined) {
      formulas[key] = translateXlsxFormulaA1References(
        rule[key], start.row - origin.row, start.column - origin.column);
    }
  }
  return formulas;
}

function remainingValidation(sheetId: string, rule: Record<string, any>, origin: any, keep: any[]) {
  const ranges = keep.map(({start, end}) => {
    const first = formatXlsxCellReference(start);
    const last = formatXlsxCellReference(end);
    return first === last ? first : first + ':' + last;
  });
  const command = {kind: 'sheet.setDataValidation' as const, sheetId, validationId: rule.id, ranges,
    ...validationFormulasAt(rule, origin, keep[0].start)};
  for (const key of ['source', 'type', 'allowBlank', 'showDropDown', 'showInputMessage', 'showErrorMessage',
    'errorStyle', 'operator', 'promptTitle', 'prompt', 'errorTitle', 'error', 'imeMode', 'referenceState', 'listText']) {
    if (rule[key] !== undefined) (command as Record<string, any>)[key] = rule[key];
  }
  return command;
}

function applicable(sheet: Record<string, any>, cell: string) {
  const coordinate = parseXlsxCellReference(cell);
  return (sheet?.dataValidations ?? []).filter((rule: Record<string, any>) => rule.ranges.some((range: any) => rangeContains(range, coordinate)));
}

function scalar(value: Record<string, any>) {
  return value?.kind === 'blank' ? null : value?.kind === 'error' ? undefined : value?.value;
}

function resultList(result: Record<string, any>, includeBlanks=false) {
  if (!result || result.kind === 'error') return undefined;
  const values = result.kind === 'array' ? result.rows.flat() : result.kind === 'sparse' ? result.values : [result];
  return values.map(scalar).filter((value: any) => value !== undefined && (includeBlanks || value !== null && value !== ''));
}

function ruleContext(calculation: Record<string, any>, rule: Record<string, any>, sheetId: string, cell: string, includeBlanks=false) {
  const anchor = parseXlsxCellRangeReference(rule.ranges[0]).start;
  const { row, column } = parseXlsxCellReference(cell);
  const evaluate = (expression: string) => calculation.evaluateAt(sheetId, cell,
    translateXlsxFormulaA1References(expression, row - anchor.row, column - anchor.column));
  return { evaluateFormula: (expression: string) => {
      const result = evaluate(expression);
      if (rule.type !== 'custom') return scalar(result) ?? undefined;
      if (result.kind === 'error' && ['#CALC!', '#NAME?', '#BLOCKED!'].includes(result.code)) return undefined;
      return (result.kind === 'number' || result.kind === 'boolean') && Boolean(result.value);
    },
    resolveList: (expression: string) => resultList(evaluate(expression), includeBlanks) };
}

function calculation(ast: SpreadsheetReadView, options: Record<string, any>) {
  return calculateXlsxModel(ast.workbook, ast.worksheets, ast.sharedStrings, { ...options, references: [] });
}

function validationVerdict(proposed: string | number,values: Record<string, any> | undefined,rule: Record<string, any>,sheetId: string,cell: string) {
  return proposed === undefined ? { reason: 'invalid-input' }
    : evaluateXlsxDataValidation(rule, proposed, ruleContext(values!, rule, sheetId, cell));
}

// Report the current AST value, including advisory rules. Do not simulate a
// write, use a live RTD projection, or expose validation prompt text.
export function currentValidationVerdicts(ast: SpreadsheetReadView,sheetId: string,cell: string,environment: any) {
  const rules=applicable(ast.worksheets.get(sheetId),cell);
  if (!rules.length) return [];
  const values=calculation(ast,{formulaEnvironment:environment});
  const proposed=scalar(values.readAt(sheetId,cell));
  return rules.map((rule: Record<string, any>)=>{
    const verdict: Record<string, any>=validationVerdict(proposed,values,rule,sheetId,cell);
    return {rule, verdict:unavailable.has(verdict.reason) ? 'unavailable' : verdict.valid ? 'valid' : 'invalid',
      reason:verdict.reason, enforced:!!rule.showErrorMessage};
  });
}

export function inspectXlsxDataValidationInputs(ast: SpreadsheetSnapshot, mutations: Iterable<any>, options: Record<string, any>) {
  let values;
  const issues = [];
  for (const { sheet: identifier, cell, originalRules } of mutations) {
    const sheet = ast.workbook.sheets.find(item => item.id === identifier || item.name === identifier);
    if (!sheet) continue;
    const rules = (originalRules ?? applicable(ast.worksheets.get(sheet.id), cell)).filter((rule: Record<string, any>) => rule.showErrorMessage);
    if (!rules.length) continue;
    values ??= calculation(ast, options);
    const proposed = scalar(values.readAt(sheet.id, cell));
    for (const rule of rules) {
      const verdict: Record<string, any> = validationVerdict(proposed,values,rule,sheet.id,cell);
      // A missing list or unevaluable constraint is not a valid write.
      // Only rules that explicitly enable an error alert reach this point.
      if (verdict.valid) continue;
      issues.push(Object.freeze({
        cell, sheetId: sheet.id, ruleId: rule.id, severity: rule.errorStyle,
        title: rule.errorTitle, message: rule.error, reason: verdict.reason,
      }));
    }
  }
  return Object.freeze(issues);
}

export function xlsxTransferValidationTargets(ast: SpreadsheetSnapshot, command: SpreadsheetEdit) {
  if (!['sheet.moveRange','sheet.copyRange','sheet.moveCell','sheet.copyCell'].includes(command.kind!)
      || ['formats','validation','column-widths','comments'].includes(command.paste)) return [];
  const sheet = ast.worksheets.get(command.destinationSheetId);
  if (!sheet?.dataValidations.some((rule: Record<string, any>) => rule.showErrorMessage)) return [];
  const result: any[] = [];
  const check = (cell: string) => {
    const originalRules = applicable(sheet,cell).filter((rule: Record<string, any>) => rule.showErrorMessage);
    if (originalRules.length) result.push({ sheet:sheet.id, cell, originalRules });
  };
  if (command.kind === 'sheet.moveCell' || command.kind === 'sheet.copyCell') check(command.destinationCell);
  else {
    const transfer = xlsxRangeMoveBounds(command);
    const {source,destination,sourceSheetId,axis} = transfer;
    if (axis) {
      const origin = ast.worksheets.get(sourceSheetId);
      for (const cell of sparseXlsxRangeCells(origin,sheet,transfer,false)) check(formatXlsxCellReference({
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

export function readXlsxValidationOptions(ast: SpreadsheetSnapshot, request: Record<string, any>, options: Record<string, any>) {
  const sheet = ast.worksheets.get(request.sheet);
  // A viewport can span several frozen panes. Evaluate its visible rules against
  // a single snapshot, including advisory rules, without making a trial edit.
  if (request.checkCells!==undefined) {
    if (!sheet || !Array.isArray(request.checkCells) || request.checkCells.length>4096)
      throw new RangeError('Invalid validation viewport');
    const invalid=[],unknown=[];
    let values: any;
    for(const cell of new Set(request.checkCells)) {
      const rules=applicable(sheet,cell);
      if(!rules.length)continue;
      values??=calculation(ast,options);
      const proposed=scalar(values.readAt(sheet.id,cell));
      const verdicts=rules.map((rule: any)=>validationVerdict(proposed,values,rule,sheet.id,cell));
      if(verdicts.some((v: Record<string, any>)=>!v.valid&&!unavailable.has(v.reason)))invalid.push(cell);
      else if(verdicts.some((v: Record<string, any>)=>unavailable.has(v.reason)))unknown.push(cell);
    }
    return {invalid,unknown};
  }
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
    const rule=applicable(sheet,request.cell).find((item: Record<string, any>)=>item.id===request.splitValidationId);
    if (!rule) throw new Error('Validation target has changed');
    const remove=parseXlsxCellRangeReference(request.splitRange??request.cell);
    const areas=rule.ranges.map(parseXlsxCellRangeReference);
    if(!areas.some((area: Record<string, any>)=>remove.start.row>=area.start.row&&remove.end.row<=area.end.row&&
      remove.start.column>=area.start.column&&remove.end.column<=area.end.column))
      throw new RangeError('Select a range within the validation rule');
    const keep=areas.flatMap((area: any)=>subtractXlsxRectangle(area,remove));
    if (!keep.length) return {};
    return {
      anchor: validationFormulasAt(rule, areas[0].start, remove.start),
      remaining: remainingValidation(request.sheet, rule, areas[0].start, keep),
    };
  }
  const rule = applicable(sheet, request.cell).find((rule: Record<string, any>) => rule.type === 'list' && !rule.showDropDown);
  if (!rule) return { options: [], total: 0 };
  const offset = Number.isSafeInteger(request.offset) && request.offset >= 0 ? request.offset : 0;
  const count = Number.isSafeInteger(request.count) && request.count > 0 ? Math.min(200, request.count) : 35;
  const values = calculation(ast, options);
  const choices = validationList(rule, ruleContext(values, rule, sheet.id, request.cell, request.includeBlanks===true));
  if (!choices) return { options: [], total: 0, issue: 'list-source-unavailable' };
  if(request.pickExisting===true){
    const names=new Set<string>();
    for(const choice of choices)if(String(choice??'').trim())names.add(String(choice));
    return {entries:[...names].sort(new Intl.Collator(request.english?'en':'zh-CN').compare)};
  }
  return { options: choices.slice(offset, offset + count), total: choices.length };
}

/** Plan only. The caller submits the returned native edits in a single undo unit. */
export function selectionRemovalPlan(ast: SpreadsheetSnapshot,request: Record<string, any>,environment?: any) {
  const sheetId=request.sheet,sheet=ast.worksheets.get(sheetId);
  if(!sheet||sheet.opaqueSource) throw new Error('Worksheet unavailable');
  const cuts=request.ranges.map(parseXlsxCellRangeReference);
  const ref=(point: XlsxCellReference)=>formatXlsxCellReference(point);
  const format=({start,end}: Record<string, any>)=>ref(start)===ref(end)?ref(start):ref(start)+':'+ref(end);
  const contains=(cell: string)=>cuts.some((area: any)=>rangeContains(format(area),parseXlsxCellReference(cell)));
  const scope=request.scope,all=scope==='all';
  const commands=[];
  const edit=(kind: string,fields: Record<string, unknown>)=>commands.push({kind:'sheet.'+kind,sheetId,...fields});
  // Freeze or compare original typed results before clearing any precedents.
  const duplicates=scope==='keepFirst'||scope==='keepLast';
  if(duplicates||scope==='constants'||scope==='formulas'||scope==='errors'){
    if(sheet.pages)throw Object.assign(new Error('请先完整加载工作表'),{code:'XLSX_GRID_NEEDS_FULL_LOAD'});
    if(duplicates||scope==='formulas')for(const area of cuts)assertXlsxPasteValues(ast,sheetId,area,environment);
    const seen=new Set();
    const cells=sheet.cells.filter((cell: XlsxWorksheetCellModel)=>cuts.some(({start,end}: Record<string, any>)=>
      cell.row>=start.row&&cell.row<=end.row&&cell.column>=start.column&&cell.column<=end.column));
    if(scope==='keepLast')cells.reverse();
    for(const cell of cells){
      const {content,reference}=cell;
      if(scope==='constants'&&(cell.formula||cell.formulaMembership))continue;
      if(scope==='formulas'&&!cell.formula)continue;
      if(!content||content.kind==='blank')continue;
      if(scope==='errors'){
        if(content.kind!=='error')continue;
        if(cell.formula)assertXlsxPasteValues(ast,sheetId,{start:cell,end:cell},environment);
      }
      if(duplicates){
        const text=content.kind==='sharedString'?ast.sharedStrings[content.index]?.text:
          content.kind==='inlineString'?content.value.text:content.kind==='formulaString'?content.value:undefined;
        if(text==='')continue;
        const key=text!==undefined?'text:'+text.toLocaleLowerCase('und'):
          content.kind+':'+(content.code??content.iso??content.value);
        if(!seen.has(key)){seen.add(key);continue}
      }
      if(commands.length>=20000)throw new RangeError('请缩小清除范围');
      if(scope==='formulas'){
        const value=content.kind==='formulaString'?{kind:'inlineString',value:{kind:'plain',text:content.value}}:content;
        edit('setTypedCell',{cell:reference,content:value});
      }else commands.push({kind:'sheet.setCell',sheet:sheetId,cell:reference,value:null});
    }
    return {commands};
  }
  if(all||scope==='contents'||scope==='styles'){
    let count=0;
    for(const area of cuts){
      const rows=area.end.row-area.start.row+1,width=area.end.column-area.start.column+1;
      if(all||scope==='contents'){
        count+=rows*width;
        if(count>20000)throw new RangeError('请缩小清除范围');
        commands.push({kind:'sheet.setRange',sheet:sheetId,startCell:ref(area.start),
          values:Array.from({length:rows},()=>Array(width).fill(null))});
      }
      if(all||scope==='styles')edit('setRangeStyle',{range:format(area),style:null});
    }
  }
  if(all||scope==='notes'){
    for(const note of sheet.comments??[])if(!xlsxThreadPlaceholderId(note.author?.name)&&contains(note.reference??note.ref))edit('deleteComment',{cell:note.reference??note.ref});
    for(const thread of sheet.reviewConversations??[])if(contains(thread.reference))edit('deleteThreadedComment',{commentId:thread.messages[0].id,deleteReplies:true});
  }
  const outside=(areas: XlsxCellRangeReference[])=>cuts.reduce((next: any[],cut: any)=>next.flatMap((area: any)=>subtractXlsxRectangle(area,cut)),areas);
  const same=(before: XlsxCellRangeReference[],after: any)=>before.length===after.length&&before.every((v,i)=>format(v)===format(after[i]));
  if(all||scope==='validation'||scope==='duplicatesAllowed'){
    for(const rule of sheet.dataValidations??[]){
      if(scope==='duplicatesAllowed'&&!duplicateValidation(rule))continue;
      const areas=rule.ranges.map(parseXlsxCellRangeReference);
      const keep=outside(areas);
      if(same(areas,keep))continue;
      if(!keep.length){edit('deleteDataValidation',{validationId:rule.id});continue}
      commands.push(remainingValidation(sheetId, rule, areas[0].start, keep));
    }
  }
  if(all||scope==='styles'||scope==='conditions'||scope==='sheetConditions'||scope==='duplicates'){
    for(const rule of sheet.conditionalFormattingRules??[]){
      if(scope==='duplicates'&&rule.type!=='duplicateValues'&&
        !(rule.type==='expression'&&duplicateExpression(rule.formulas?.[0])))continue;
      const areas=rule.ranges.map(parseXlsxCellRangeReference);
      const keep=scope==='sheetConditions'?[]:outside(areas);
      if(same(areas,keep))continue;
      if(!keep.length)edit('deleteConditionalFormattingRule',{ruleId:rule.id});
      else{
        const formulas=(rule.formulas??[]).map((formula: any)=>translateXlsxFormulaA1References(formula,
          keep[0].start.row-areas[0].start.row,keep[0].start.column-areas[0].start.column));
        edit('setConditionalFormattingRule',{...rule,ruleId:rule.id,ranges:keep.map(format),formulas});
      }
    }
  }
  if(all||scope==='hyperlinks'){
    for(const link of sheet.hyperlinks??[]){
      const original=parseXlsxCellRangeReference(link.reference);
      const keep=outside([original]);
      if(same([original],keep))continue;
      edit('deleteHyperlink',{range:link.reference});
      for(const area of keep)edit('setHyperlink',{range:format(area),target:link.target,location:link.location,display:link.display,tooltip:link.tooltip});
    }
  }
  return {commands};
}
