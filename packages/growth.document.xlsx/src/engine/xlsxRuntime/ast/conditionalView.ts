// @ts-nocheck
import { evaluateXlsxConditionalFormatting } from '../spreadsheet/dataSemantics.js';
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { applyConditionalFormattingToCells } from '../spreadsheet/cellPresentation.js';

const decisions=new WeakMap();
function conditionContext(ast,sheet) {
  let sheets=decisions.get(ast);
  if (!sheets) decisions.set(ast,sheets=new WeakMap());
  let cached=sheets.get(sheet);
  if(cached) return cached;
  let calculation;
  const rules=[...sheet.conditionalFormattingRules].sort((a,b)=>a.priority-b.priority);
  const bounds=new Map(rules.map(rule=>[rule,rule.ranges.map(parseXlsxCellRangeReference)]));
  const covers=(rule,cell)=>bounds.get(rule).some(({start,end})=>
    cell.row>=start.row && cell.row<=end.row && cell.column>=start.column && cell.column<=end.column);
  const formula=(rule,cell,expression)=>{
    if (typeof expression!=='string') return;
    calculation ??= calculateXlsxModel(ast.workbook,ast.worksheets,ast.sharedStrings,{references:[],snapshot:true});
    const anchor=bounds.get(rule)[0].start;
    const translated=translateXlsxFormulaA1References(expression,cell.row-anchor.row,cell.column-anchor.column);
    const value=calculation.evaluateAt(sheet.id,cell.ref??cell.reference,translated);
    if (['boolean','number','text'].includes(value.kind)) return value.value;
  };
  const lists=new Map();
  const values=rule=>{
    if(!lists.has(rule)) lists.set(rule,sheet.cells.filter(c=>covers(rule,c)).map(({content:v})=>
      v?.kind==='sharedString'?ast.sharedStrings[v.index]?.text:v?.value?.text??v?.value??v?.code??v?.iso??null));
    return lists.get(rule);
  };
  cached={rules,covers,formula,values,hasNumber:rules.some(rule=>rule.differentialStyle?.numberFormat)};
  sheets.set(sheet,cached);
  return cached;
}

export function conditionalMatches(ast,sheet,cell,value) {
  if(!sheet.conditionalFormattingRules?.length || sheet.pages)return [];
  const context=conditionContext(ast,sheet);
  const matches=[];
  for(const rule of context.rules){
    if(!context.covers(rule,cell))continue;
    const values=['top10','aboveAverage','uniqueValues','duplicateValues'].includes(rule.type)?context.values(rule):[];
    if(!evaluateXlsxConditionalFormatting(rule,value,{values,evaluateFormula:expr=>context.formula(rule,cell,expr)}))continue;
    matches.push(rule);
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
    const values=['top10','aboveAverage','uniqueValues','duplicateValues'].includes(rule.type)?context.values(rule):[];
    if (evaluateXlsxConditionalFormatting(rule,value,{values,evaluateFormula:expr=>context.formula(rule,cell,expr)})) return code;
  }
}

export function projectXlsxConditionalRows(ast, worksheet, rows) {
  if (!worksheet || worksheet.opaqueSource) return rows;
  const rules = worksheet.conditionalFormattingRules;
  if (!rules.length && !rows.some(row => row.cells.some(cell => cell.conditionalFormatting))) return rows;
  const projected = rows.map(row => ({ ...row, cells: row.cells.map(({ conditionalFormatting, ...cell }) => cell) }));
  const context=conditionContext(ast,worksheet);
  applyConditionalFormattingToCells(projected,context.rules,context.formula,context.values);
  if (context.hasNumber) for (const row of projected) for (const cell of row.cells) {
    const raw = cell.rawValue ?? cell.value;
    const scalar = ['number','date'].includes(cell.textKind) && Number.isFinite(Number(raw)) ? Number(raw) : raw;
    const code = conditionalNumberCode(ast,worksheet,cell,scalar);
    if (code && (typeof scalar==='string'||typeof scalar==='number')) {
      cell.value = evaluateXlsxNumberFormat(scalar,code,{dateSystem:ast.workbook.properties.dateSystem}).text;
      cell.style = {...cell.style,numberFormat:code};
    }
  }
  return projected;
}
