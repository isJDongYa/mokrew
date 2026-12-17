// @ts-nocheck
import { duplicateExpression, duplicateKey } from './duplicateRules.js';
import { evaluateXlsxConditionalFormatting } from '../spreadsheet/dataSemantics.js';
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { cellAt } from './gridIndex.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { conditionalCalendar, applyConditionalFormattingToCells, conditionalVisualPresentation, orderedVisualValues } from '../spreadsheet/cellPresentation.js';

const decisions=new WeakMap();
function conditionContext(ast,sheet) {
  let sheets=decisions.get(ast);
  if (!sheets) decisions.set(ast,sheets=new WeakMap());
  let cached=sheets.get(sheet);
  if(cached) return cached;
  let calculation;
  const dateSystem=xlsxCalendarSystem(ast.workbook);
  const rules=sheet.conditionalFormattingRules.filter(rule=>rule.type).sort((a,b)=>a.priority-b.priority);
  const bounds=new Map(rules.map(rule=>[rule,rule.ranges.map(parseXlsxCellRangeReference)]));
  const covers=(rule,cell)=>bounds.get(rule).some(({start,end})=>
    cell.row>=start.row && cell.row<=end.row && cell.column>=start.column && cell.column<=end.column);
  const duplicateCounts=new Map();
  const formula=(rule,cell,expression)=>{
    if (typeof expression!=='string') return;
    const exact=duplicateExpression(expression);
    if(exact&&exact.anchor===bounds.get(rule)[0].startCell){
      let counts=duplicateCounts.get(rule);
      if(!counts){
        const {area}=exact;
        counts=new Map();
        for(const point of sheet.cells){
          if(point.row<area.start.row||point.row>area.end.row||point.column<area.start.column||point.column>area.end.column)continue;
          const key=duplicateKey(scalar(point));
          if(key!==undefined)counts.set(key,(counts.get(key)??0)+1);
        }
        duplicateCounts.set(rule,counts);
      }
      return counts.get(duplicateKey(cellValue(cell)))>1;
    }
    calculation ??= calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{references:[],snapshot:true});
    const anchor=bounds.get(rule)[0].start;
    const translated=translateXlsxFormulaA1References(expression,cell.row-anchor.row,cell.column-anchor.column);
    const value=calculation.evaluateAt(sheet.id,cell.ref??cell.reference,translated);
    if (['boolean','number','text'].includes(value.kind)) return value.value;
  };
  // Always evaluate against AST scalars, including for shared strings,
  // booleans and cells whose display text is already formatted.
  const scalar=({content:v})=>v?.kind==='sharedString'?ast.sharedStrings[v.index]?.text:
    v?.value?.text??v?.value??v?.code??v?.iso??null;
  const cellValue=point=>scalar(cellAt(sheet.cells,point)??{});
  const lists=new Map(), sorted=new Map();
  const values=rule=>{
    if(!lists.has(rule)) lists.set(rule,sheet.cells.filter(c=>covers(rule,c)).map(scalar));
    return lists.get(rule);
  };
  const match=(rule,cell,value)=>{
    const evaluateFormula=expr=>formula(rule,cell,expr);
    if(rule.visual){
      if(!sorted.has(rule))sorted.set(rule,orderedVisualValues(values(rule)));
      const activeVisual=conditionalVisualPresentation(rule.visual,value,sorted.get(rule),evaluateFormula);
      return activeVisual && {...rule,activeVisual};
    }
    const group=['top10','aboveAverage','uniqueValues','duplicateValues'].includes(rule.type);
    const calendar=rule.type==='timePeriod'?conditionalCalendar(dateSystem):undefined;
    return evaluateXlsxConditionalFormatting(rule,value,{...calendar,values:group?values(rule):[],evaluateFormula}) ? rule : undefined;
  };
  cached={rules,covers,formula,values,match,cellValue,dateSystem,hasNumber:rules.some(rule=>rule.differentialStyle?.numberFormat)};
  sheets.set(sheet,cached);
  return cached;
}

export function conditionalMatches(ast,sheet,cell,value) {
  if(!sheet.conditionalFormattingRules?.length || sheet.pages)return [];
  const context=conditionContext(ast,sheet);
  const matches=[];
  for(const rule of context.rules){
    if(!context.covers(rule,cell))continue;
    const matched=context.match(rule,cell,value);
    if(!matched)continue;
    // A second visual of the same kind still matches and can stop
    // evaluation, but the higher-priority visual is the one displayed.
    const shadowed=matched.activeVisual && matches.some(prior=>prior.activeVisual?.kind===matched.activeVisual.kind);
    matches.push(shadowed ? rule : matched);
    if(rule.stopIfTrue)break;
  }
  return matches;
}

export function conditionalNumberCode(ast,sheet,cell,value){
  if (!sheet.conditionalFormattingRules?.length || sheet.pages) return;
  const context=conditionContext(ast,sheet);
  if (!context.hasNumber) return;
  for(const rule of context.rules){
    const code=rule.differentialStyle?.numberFormat?.code;
    if (!code && !rule.stopIfTrue || !context.covers(rule,cell)) continue;
    if(context.match(rule,cell,value)) return code;
  }
}

export function projectXlsxConditionalRows(ast, worksheet, rows) {
  if (!worksheet || worksheet.opaqueSource) return rows;
  const rules = worksheet.conditionalFormattingRules;
  if (!rules.length && !rows.some(row => row.cells.some(cell => cell.conditionalFormatting))) return rows;
  const projected = rows.map(row => ({ ...row, cells: row.cells.map(({ conditionalFormatting, ...cell }) => cell) }));
  const context=conditionContext(ast,worksheet);
  applyConditionalFormattingToCells(projected,context.rules,context.formula,context.values,context.cellValue,context.dateSystem);
  if (context.hasNumber) for (const row of projected) for (const cell of row.cells) {
    const scalar = context.cellValue(cell);
    const code = conditionalNumberCode(ast,worksheet,cell,scalar);
    if (code && (typeof scalar==='string'||typeof scalar==='number')) {
      cell.value = evaluateXlsxNumberFormat(scalar,code,{dateSystem:ast.workbook.properties.dateSystem}).text;
      cell.style = {...cell.style,numberFormat:code};
    }
  }
  return projected;
}
