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
import type { Rule } from '../spreadsheet/cellPresentation.js';
import type { Scalar } from '../spreadsheet/dataSemantics.js';
import type { CalculationSheet, CalendarWorkbook, StringTable } from '../spreadsheet/calculationTypes.js';
import type { XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { duplicateExpression, duplicateKey } from './duplicateRules.js';
import { evaluateXlsxConditionalFormatting } from '../spreadsheet/dataSemantics.js';
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { cellAt } from './gridIndex.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { conditionalCalendar, applyConditionalFormattingToCells, conditionalVisualPresentation, orderedVisualValues } from '../spreadsheet/cellPresentation.js';

type ConditionReader = {
  workbook?: CalendarWorkbook;
  worksheets?: ReadonlyMap<string,CalculationSheet>;
  sharedStrings?: StringTable;
};
type Point = XlsxCellReference & {reference?:string;ref?:string};
type Source = {content?:{kind:string;index?:number;value?:unknown;code?:string;iso?:string}};
type ConditionalSheet = {id?:string;cells:readonly (XlsxCellReference&Source)[];pages?:object;
  opaqueSource?:boolean;conditionalFormattingRules?:readonly Rule[]};
type Matched = Rule & {activeVisual?:ReturnType<typeof conditionalVisualPresentation>};
type PreviewRow = {index:number; cells: {ref:string;row:number;column:number;value?:import('../spreadsheet/spreadsheetTypes.js').XlsxCellValue;
  rawValue?:unknown;textKind?:string;conditionalFormatting?:object;rowSpan?:number;colSpan?:number;
  dataType?:{icon?:{visible:boolean}};style?:import('@mokrew/contracts/document-engine').DocumentFields}[]};
const decisions=new WeakMap<ConditionReader,WeakMap<ConditionalSheet,ReturnType<typeof buildContext>>>();
function conditionContext(ast:ConditionReader,sheet:ConditionalSheet) {
  let sheets=decisions.get(ast);
  if (!sheets) decisions.set(ast,sheets=new WeakMap<ConditionalSheet,ReturnType<typeof buildContext>>());
  let cached=sheets.get(sheet);
  if(cached) return cached;
  cached=buildContext(ast,sheet);
  sheets.set(sheet,cached);
  return cached;
}
function buildContext(ast:ConditionReader,sheet:ConditionalSheet){
  let calculation:ReturnType<typeof calculateXlsxModel>|undefined;
  const dateSystem=ast.workbook?xlsxCalendarSystem(ast.workbook):'1900';
  const rules=(sheet.conditionalFormattingRules??[]).filter(rule=>rule.type).sort((a,b)=>a.priority-b.priority);
  const bounds=new Map<Rule, XlsxCellRangeReference[]>(rules.map((rule)=>[rule,rule.ranges.map(parseXlsxCellRangeReference)]));
  const covers=(rule:Rule,cell:XlsxCellReference)=>bounds.get(rule)?.some(({start,end})=>
    cell.row>=start.row && cell.row<=end.row && cell.column>=start.column && cell.column<=end.column);
  const duplicateCounts=new Map<Rule,Map<string,number>>();
  const formula=(rule:Rule,cell:Point,expression:string)=>{
    if (typeof expression!=='string') return;
    const exact=duplicateExpression(expression);
    if(exact&&exact.anchor===bounds.get(rule)?.[0]?.startCell){
      let counts=duplicateCounts.get(rule);
      if(!counts){
        const {area}=exact;
        counts=new Map<string,number>();
        for(const point of sheet.cells){
          if(point.row<area.start.row||point.row>area.end.row||point.column<area.start.column||point.column>area.end.column)continue;
          const key=duplicateKey(scalar(point));
          if(key!==undefined)counts.set(key,(counts.get(key)??0)+1);
        }
        duplicateCounts.set(rule,counts);
      }
      const key=duplicateKey(cellValue(cell));
      return key!==undefined && (counts.get(key)??0)>1;
    }
    if(!ast.workbook||!ast.worksheets||!sheet.id)return;
    calculation ??= calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings??[],{references:[],snapshot:true});
    const anchor=bounds.get(rule)?.[0]?.start;
    if(!anchor)return;
    const translated=translateXlsxFormulaA1References(expression,cell.row-anchor.row,cell.column-anchor.column);
    const value=calculation.evaluateAt(sheet.id,cell.ref??cell.reference??formatXlsxCellReference(cell),translated);
    if(value.kind==='boolean'||value.kind==='number'||value.kind==='text') return value.value;
    return undefined;
  };
  // Always evaluate against AST scalars, including for shared strings,
  // booleans and cells whose display text is already formatted.
  const scalar=({content:v}:Source):Scalar=>{
    if(!v||v.kind==='blank')return null;
    if(v.kind==='sharedString' && v.index!==undefined)return ast.sharedStrings?.[v.index]?.text;
    if(v.kind==='error')return v.code;
    if(v.kind==='date')return v.iso;
    const raw=v.value;
    if(typeof raw==='object'&&raw&&'text' in raw&&typeof raw.text==='string')return raw.text;
    return typeof raw==='number'||typeof raw==='string'||typeof raw==='boolean'?raw:null;
  };
  const cellValue=(point:XlsxCellReference)=>scalar(cellAt(sheet.cells,point)??{});
  const lists=new Map<Rule,Scalar[]>(), sorted=new Map<Rule,number[]>();
  const values=(rule:Rule)=>{
    if(!lists.has(rule)) lists.set(rule,sheet.cells.filter((c)=>covers(rule,c)).map(scalar));
    return lists.get(rule)??[];
  };
  const match=(rule:Rule,cell:Point,value:Scalar):Matched|undefined=>{
    const evaluateFormula=(expr:string)=>formula(rule,cell,expr);
    if(rule.visual){
      if(!sorted.has(rule))sorted.set(rule,orderedVisualValues(values(rule)));
      const activeVisual=conditionalVisualPresentation(rule.visual,value,sorted.get(rule),evaluateFormula);
      return activeVisual && {...rule,activeVisual};
    }
    const group=['top10','aboveAverage','uniqueValues','duplicateValues'].includes(rule.type??'');
    const calendar=rule.type==='timePeriod'?conditionalCalendar(dateSystem):undefined;
    return evaluateXlsxConditionalFormatting(rule,value,{...calendar,values:group?values(rule):[],evaluateFormula}) ? rule : undefined;
  };
  return {rules,covers,formula,values,match,cellValue,dateSystem,hasNumber:rules.some((rule)=>rule.differentialStyle?.numberFormat)};
}

export function conditionalMatches(ast:ConditionReader,sheet:ConditionalSheet,cell:Point,value:Scalar) {
  if(!sheet.conditionalFormattingRules?.length || sheet.pages)return [];
  const context=conditionContext(ast,sheet);
  const matches:Matched[]=[];
  for(const rule of context.rules){
    if(!context.covers(rule,cell))continue;
    const matched=context.match(rule,cell,value);
    if(!matched)continue;
    // A second visual of the same kind still matches and can stop
    // evaluation, but the higher-priority visual is the one displayed.
    const shadowed: boolean | undefined=matched.activeVisual && matches.some(prior=>prior.activeVisual?.kind===matched.activeVisual?.kind);
    matches.push(shadowed ? rule : matched);
    if(rule.stopIfTrue)break;
  }
  return matches;
}

export function conditionalNumberCode(ast:ConditionReader,sheet:ConditionalSheet,cell:Point,value:Scalar){
  if (!sheet.conditionalFormattingRules?.length || sheet.pages) return;
  const context=conditionContext(ast,sheet);
  if (!context.hasNumber) return;
  for(const rule of context.rules){
    const code=rule.differentialStyle?.numberFormat?.code;
    if (!code && !rule.stopIfTrue || !context.covers(rule,cell)) continue;
    if(context.match(rule,cell,value)) return code;
  }
  return undefined;
}

export function projectXlsxConditionalRows(ast:ConditionReader,worksheet:ConditionalSheet,rows:PreviewRow[]) {
  if (!worksheet || worksheet.opaqueSource) return rows;
  const rules = worksheet.conditionalFormattingRules??[];
  if (!rules.length && !rows.some(row => row.cells.some((cell) => cell.conditionalFormatting))) return rows;
  const projected = rows.map(row => ({ ...row, cells: row.cells.map(({ conditionalFormatting, ...cell }) => cell) }));
  const context=conditionContext(ast,worksheet);
  applyConditionalFormattingToCells(projected,context.rules,context.formula,context.values,context.cellValue,context.dateSystem);
  if (context.hasNumber) for (const row of projected) for (const cell of row.cells) {
    const scalar = context.cellValue(cell);
    const code = conditionalNumberCode(ast,worksheet,cell,scalar);
    if (code && (typeof scalar==='string'||typeof scalar==='number')) {
      cell.value = evaluateXlsxNumberFormat(scalar,code,{dateSystem:ast.workbook?.properties.dateSystem??'1900'}).text;
      cell.style = {...cell.style,numberFormat:code};
    }
  }
  return projected;
}
