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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {
  CalculationContext, SpreadsheetDataToolView, XlsxScenarioCollectionModel, XlsxTypedCellContentEdit,
} from '../spreadsheet/spreadsheetTypes.js';
import type { CalculationCell, CalculationSheet, CalculationOptions, StringTable } from '../spreadsheet/calculationTypes.js';
import type { ScalarLiteral } from '../spreadsheet/formulaDynamicArrays.js';
import { isList } from '../spreadsheet/array.js';
import { groupedFormulas } from '../ast/gridIndex.js';
import { calculateXlsxModel } from '../spreadsheet/formulaCalculation.js';
import { formatXlsxCellReference as address, parseXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { applyXlsxNativeReportCellWrites } from '../spreadsheet/analysisReportEditor.js';
import { applyXlsxSetScenariosEdit } from '../spreadsheet/worksheetReviewEditor.js';
import { invalidateXlsxCalculationChain } from '../spreadsheet/calculationChain.js';

type TrialSheet = CalculationSheet & {id?:string;scenarios?:XlsxScenarioCollectionModel};
type TrialReader = {workbook:SpreadsheetDataToolView['workbook'];sharedStrings?:StringTable;worksheets:ReadonlyMap<string,TrialSheet>};
type Variable = readonly [string,number];
type TableCell = {cell:string;content:Exclude<ScalarLiteral,{kind:'text'}>
  | {kind:'formulaString';value:string} | {kind:'inlineString';value:{kind:'plain';text:string}};
  formula?:{kind:'dataTable';range:string;twoDimensional:boolean;rowInput:boolean;inputCell1:string;inputCell2?:string}};
type NumberInput = number|string;
type TableRequest = {range?: string;orientation?: string;input1?: string;input2?: string};
type GoalRequest = {action?:string;input?:string;target?:string;goal?:NumberInput;minimum?:NumberInput;maximum?:NumberInput};
type Request = TableRequest & GoalRequest & {
  kind?:string;sheetId?:string;visible?:readonly string[];proposed?:number;
  name?:string;comment?:string;inputs?:readonly {reference:string;value:string|number|boolean}[];
};

const numericText = /^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[-+]?\d+)?$/iu;
const coordinate = (row: number,column: number) => address({row,column});
const normalizeCell = (ref: string) => address(parseXlsxCellReference(ref));
const maximumResults = 400;

export function readXlsxWhatIf(ast: TrialReader, request: Request, formulaEnvironment: CalculationContext | undefined) {
  const sheet = request.sheetId && ast.worksheets.get(request.sheetId);
  if (!sheet || sheet.opaqueSource || !sheet.id) throw new Error('找不到模拟分析工作表');
  if (request.action === 'scenarios') return sheet.scenarios ?? {items:[],summaryRanges:[]};
  if (request.action === 'table') {
    const plan = planXlsxTable(ast,sheet,request,formulaEnvironment);
    return {range:plan.range.reference, rows:plan.rows.map(row => row.map(cell=>'value' in cell.content ? cell.content.value : cell.content.kind==='error' ? cell.content.code : ''))};
  }
  if (request.action === 'seek') {
    const solution=seek(ast,sheet,request,formulaEnvironment);
    const sheetId=sheet.id;
    if (solution.found && isList(request.visible)) {
      const visible=new Set(request.visible);
      const refs=sheet.cells.filter((cell)=>cell.formula && visible.has(cell.reference)).map((cell)=>cell.reference);
      if (refs.length) {
        const model=trial(ast,sheet,refs,[[solution.input,solution.proposed]],formulaEnvironment);
        const preview=refs.flatMap((ref)=>{
          const value=model.value(sheetId,ref);
          return value?.kind==='number'?[{ref,value:value.value}]:[];
        });
        return {...solution,preview};
      }
    }
    return solution;
  }
  throw new Error('无效的模拟分析命令');
}

export function applyXlsxWhatIf(entries: Map<string, Uint8Array>, command: Request, ast: SpreadsheetDataToolView, formulaEnvironment: CalculationContext | undefined) {
  const sheet = command.sheetId && ast.worksheets.get(command.sheetId);
  if (!sheet || sheet.opaqueSource || !sheet.id) throw new Error('找不到模拟分析工作表');
  if (command.kind === 'sheet.createWhatIfTable') {
    const plan = planXlsxTable(ast,sheet,command,formulaEnvironment);
    applyXlsxNativeReportCellWrites(entries,{ sheetId:sheet.id,writes:plan.rows.flat() });
    invalidateXlsxCalculationChain(entries);
    return;
  }
  if (command.kind === 'sheet.applyGoalSeek') {
    const expected = seek(ast,sheet,command,formulaEnvironment);
    if (!expected.found || expected.proposed !== command.proposed) throw new Error('目标或输入已变化，请重新预览单变量求解');
    applyXlsxNativeReportCellWrites(entries,{ sheetId:sheet.id,writes:[{cell:expected.input,content:{kind:'number',value:expected.proposed}}] });
    invalidateXlsxCalculationChain(entries);
    return;
  }
  const scenarios = sheet.scenarios ?? { items:[],summaryRanges:[] };
  if (command.kind === 'sheet.saveWhatIfScenario') {
    const name=String(command.name ?? '').trim();
    if (!name || name.length>255 || !isList(command.inputs) || !command.inputs.length || command.inputs.length>32)
      throw new Error('请输入方案名称和 1 到 32 个变量');
    if (scenarios.items.some((item)=>item.name.toLocaleLowerCase('und')===name.toLocaleLowerCase('und')))
      throw new Error('此工作表已有同名方案');
    const index = cellIndex(sheet);
    const inputs = command.inputs.map(({reference,value})=>{
      const cell = normalizeCell(reference);
      assertVariable(index.get(cell),cell);
      const lexical = String(value);
      scenarioValue(lexical,index.get(cell)?.content);
      const numberFormatId=sheet.cellPresentations.get(cell)?.resolvedStyle.numberFormat.id;
      return {reference:cell,value:lexical,...(numberFormatId ? {numberFormatId} : {})};
    });
    applyXlsxSetScenariosEdit(entries,{sheetId:sheet.id,scenarios:{...scenarios,
      items:[...scenarios.items,{name,inputs,...(command.comment ? {comment:String(command.comment)} : {})}] }});
    return;
  }
  if (command.kind === 'sheet.applyWhatIfScenario') {
    const active=scenarios.items.findIndex((item)=>item.name===command.name);
    if (active<0) throw new Error('请选择此工作表内已保存的方案');
    const index = cellIndex(sheet);
    const writes=itemAt(scenarios.items, active).inputs.filter((input)=>!input.deleted && !input.undone).map((input)=>{
      assertVariable(index.get(input.reference),input.reference);
      return {cell:input.reference,content:scenarioValue(input.value,index.get(input.reference)?.content)};
    });
    if (!writes.length) throw new Error('该方案没有可以应用的变量');
    applyXlsxSetScenariosEdit(entries,{sheetId:sheet.id,scenarios:{...scenarios,current:active,show:active}});
    applyXlsxNativeReportCellWrites(entries,{sheetId:sheet.id,writes});
    invalidateXlsxCalculationChain(entries);
    return;
  }
  throw new Error('无效的模拟分析操作');
}

function scenarioValue(value:string,previous:CalculationCell['content']):XlsxTypedCellContentEdit {
  const trimmed=value.trim();
  if (previous?.kind==='boolean') {
    if (!/^(true|false)$/iu.test(trimmed)) throw new Error('布尔变量须为 TRUE 或 FALSE');
    return {kind:'boolean',value:trimmed.toUpperCase()==='TRUE'};
  }
  if (previous?.kind==='number' || !previous && numericText.test(trimmed)) {
    return {kind:'number',value:finite(trimmed,'方案数字')};
  }
  if (!value) return {kind:'blank'};
  if (previous && ['date','serialDateTime','time','duration','error'].includes(previous.kind)) {
    throw new Error('请先将方案变量改为数值、布尔值或文本');
  }
  return {kind:'inlineString',value:{kind:'plain',text:value}};
}

function assertVariable(cell: CalculationCell | undefined,reference: string | undefined) {
  if (cell?.formula || cell?.formulaMembership || cell?.metadata)
    throw new Error('模拟输入不能替换公式或元数据所在单元格：'+reference);
}
function cellIndex(sheet: TrialSheet) { return new Map(sheet.cells.map((cell)=>[cell.reference,cell])); }
function inputNumber(cell:CalculationCell|undefined) {
  const value=cell?.content;
  if(value && 'value' in value && (typeof value.value==='string'||typeof value.value==='number'))return value.value;
  return undefined;
}
function finite(value: NumberInput|undefined,label: string) {
  const number = typeof value==='number' ? value : typeof value==='string' && numericText.test(value.trim()) ? Number(value) : NaN;
  if (!Number.isFinite(number)) throw new RangeError(label+'必须是有限数值');
  return number;
}

function trial(ast: TrialReader,sheet: TrialSheet,targets: readonly string[],variables: readonly Variable[],formulaEnvironment: CalculationContext | undefined) {
  const sheetId=sheet.id;
  if(!sheetId)throw new Error('找不到模拟分析工作表');
  const updates=new Map(variables);
  const cells:CalculationCell[]=sheet.cells.filter((cell)=>!updates.has(cell.reference));
  for (const [reference,value] of updates) cells.push({reference,...parseXlsxCellReference(reference),content:{kind:'number',value}});
  const modeled=new Map<string,CalculationSheet>(ast.worksheets);
  modeled.set(sheetId,{...sheet,cells});
  return calculateXlsxModel(ast.workbook,modeled,ast.sharedStrings??[],{
    references:targets.map(target=>[sheetId,target]),preserveUnavailable:false,skipDataTables:true,...optionalField('formulaEnvironment', formulaEnvironment),
  });
}

function evaluate(ast: TrialReader,sheet: TrialSheet,target: string,variables: readonly Variable[],formulaEnvironment: CalculationContext | undefined) {
  if(!sheet.id)throw new Error('找不到模拟分析工作表');
  return trial(ast,sheet,[target],variables,formulaEnvironment).value(sheet.id,target);
}

export function recalculateXlsxWhatIfTables(ast: SpreadsheetDataToolView,selection: CalculationOptions,options: CalculationOptions) {
  const updated=new Map<string,Map<string,ScalarLiteral>>();
  if (selection.references!==undefined && ast.workbook.calculation?.mode==='autoNoTable') return updated;
  for (const [sheetId,sheet] of ast.worksheets) {
    if (sheet.opaqueSource || selection.sheetId && selection.sheetId!==sheetId) continue;
    for (const cell of groupedFormulas(sheet.cells)) {
      const formula=cell.formula;
      if (formula?.kind!=='dataTable' || formula.text || !formula.inputCell1 || formula.input1Deleted || formula.input2Deleted) continue;
      const {start,end}=formula.range;
      if (start.row<2 || start.column<2) continue;
      let result: ReturnType<typeof planXlsxTable> | undefined;
      try {
        result=planXlsxTable(ast,sheet,{
          orientation:formula.twoDimensional?'two':formula.rowInput?'row':'column',
          range:coordinate(start.row-1,start.column-1)+':'+coordinate(end.row,end.column),
          input1:formula.inputCell1,...optionalField('input2', formula.inputCell2),
        },options?.formulaEnvironment,true);
      } catch {
        // Preserve native saved values when this authored table has an unsupported input shape.
        continue;
      }
      const stored=updated.get(sheetId) ?? new Map<string,ScalarLiteral>();
      for (const item of result.rows.flat()) {
        if (item.content.kind==='error' && ['#NAME?','#BLOCKED!','#CALC!'].includes(item.content.code)) continue;
        const value:ScalarLiteral=item.content.kind==='formulaString' ? {kind:'text',value:item.content.value}
          : item.content.kind==='inlineString' ? {kind:'text',value:item.content.value.text} : item.content;
        stored.set(item.cell,value);
      }
      if (stored.size) updated.set(sheetId,stored);
    }
  }
  return updated;
}

function planXlsxTable(ast: TrialReader,sheet: TrialSheet,request: Request,formulaEnvironment: CalculationContext | undefined,refresh=false) {
  const orientation=request.orientation;
  if (!orientation || !['column','row','two'].includes(orientation) || !request.range || !request.input1 || orientation==='two' && !request.input2) throw new Error('请选择行、列或双变量数据表');
  const range=parseXlsxCellRangeReference(request.range);
  const {start,end}=range;
  const rowCount=end.row-start.row;
  const columnCount=end.column-start.column;
  if (!rowCount || !columnCount || rowCount*columnCount>maximumResults) throw new RangeError('数据表结果范围须包含 1 到 '+maximumResults+' 格');
  const index=cellIndex(sheet);
  const input1=normalizeCell(request.input1);
  const input2=orientation==='two' ? normalizeCell(request.input2??'') : undefined;
  if (input1===input2) throw new Error('双变量必须采用两个不同的输入单元格');
  for (const reference of [input1,input2].filter(input=>input!==undefined)) {
    const cell=parseXlsxCellReference(reference);
    if (cell.row>=start.row && cell.row<=end.row && cell.column>=start.column && cell.column<=end.column)
      throw new Error('输入变量须在模拟表区域之外：'+reference);
    assertVariable(index.get(reference),reference);
  }
  for (const item of sheet.mergedRanges ?? []) {
    const merged=parseXlsxCellRangeReference(item.reference);
    if (merged.start.row<=end.row && merged.end.row>=start.row && merged.start.column<=end.column && merged.end.column>=start.column)
      throw new Error('模拟数据表区域不能与合并单元格相交');
  }
  const output = parseXlsxCellRangeReference(coordinate(start.row+1,start.column+1)+':'+coordinate(end.row,end.column));
  const rows: TableCell[][]=[];
  for (let row=start.row+1;row<=end.row;row++) {
    const line: TableCell[]=[];
    for (let column=start.column+1;column<=end.column;column++) {
      const cell=coordinate(row,column);
      const occupied=index.get(cell);
      if (!refresh && (occupied?.content || occupied?.formula || occupied?.formulaMembership || occupied?.metadata))
        throw new Error('模拟表生成区域已有内容：'+cell);
      const target=orientation==='two' ? coordinate(start.row,start.column)
        : orientation==='column' ? coordinate(start.row,column) : coordinate(row,start.column);
      const targetFormula=index.get(target)?.formula;
      if (!targetFormula || targetFormula.kind==='dataTable')
        throw new Error('找不到模拟表结果公式：'+target);
      const header=orientation==='column' ? coordinate(row,start.column) : coordinate(start.row,column);
      const numberAt=(ref: string)=>finite(inputNumber(index.get(ref)),ref+' 的变量');
      const vars:Variable[]=[[input1,numberAt(header)]];
      if(input2)vars.push([input2,numberAt(coordinate(row,start.column))]);
      const result=evaluate(ast,sheet,target,vars,formulaEnvironment);
      if (result.kind!=='number' && result.kind!=='boolean' && result.kind!=='text' && result.kind!=='error' && result.kind!=='blank')
        throw new Error('该结果公式不能生成一个标量值：'+target);
      const content=result.kind==='text' ? {kind:'formulaString' as const,value:result.value} : result;
      const formula=cell===output.startCell ? {
        kind:'dataTable' as const,range:output.reference,twoDimensional:orientation==='two',rowInput:orientation==='row',
        inputCell1:input1,...(input2 ? {inputCell2:input2} : {}),
      } : undefined;
      // Text result cells without a formula are proper inline strings instead of untyped formula caches.
      const scalar=!formula && content.kind==='formulaString' ? {kind:'inlineString' as const, value:{kind:'plain' as const,text:content.value}} : content;
      line.push({cell,content:scalar,...(formula ? {formula} : {})});
    }
    rows.push(line);
  }
  return {range:output,rows};
}

function seek(ast: TrialReader,sheet: TrialSheet,request: Request,formulaEnvironment: CalculationContext | undefined) {
  if (!request.input || !request.target) throw new Error('求解目标必须是另一格中的结果公式');
  const input=normalizeCell(request.input);
  const target=normalizeCell(request.target);
  const index=cellIndex(sheet);
  assertVariable(index.get(input),input);
  if (!index.get(target)?.formula || target===input) throw new Error('求解目标必须是另一格中的结果公式');
  const current=finite(inputNumber(index.get(input)),'当前输入');
  const goal=finite(request.goal,'目标值');
  const automatic=request.minimum===undefined && request.maximum===undefined && request.action==='seek';
  let min: number | undefined,max: number | undefined;
  if(!automatic){
    min=finite(request.minimum,'下界');max=finite(request.maximum,'上界');
    if(min>=max)throw new RangeError('求解下界须小于上界');
  }
  function at(value: number): number;
  function at(value: number, probe: true): number | undefined;
  function at(value: number,probe=false) {
    const result=evaluate(ast,sheet,target,[[input,value]],formulaEnvironment);
    if (probe && (result?.kind!=='number'||!Number.isFinite(result.value)))return;
    if (result?.kind!=='number') throw new Error('此输入区间存在非数值结果：'+value);
    return result.value;
  };
  const baseline=at(current);
  const tolerance=Math.max(1e-9,Math.abs(goal)*1e-10);
  if (automatic) {
    // Bracket from the actual input in both directions. Send the resulting
    // interval with the command so the write repeats the exact bounded solve.
    let step=Math.max(1,Math.abs(current)*.01);
    outer:for(let i=0;i<32;i++,step*=2){
      for(const sign of [1,-1]){
        const probe=current+sign*step;
        if(!Number.isFinite(probe))continue;
        const sample=at(probe,true);
        if(sample===undefined)continue;
        let other=probe;
        if(i===0 && sample!==baseline){
          const estimate=current+(goal-baseline)/(sample-baseline)*(probe-current);
          if(estimate!==current && Number.isFinite(estimate)){
            const y=at(estimate,true);
            if(y!==undefined&&Math.abs(y-goal)<=tolerance)other=estimate;
          }
        }
        if(other!==probe||Math.abs(sample-goal)<=tolerance||Math.sign(sample-goal)!==Math.sign(baseline-goal)||Math.abs(baseline-goal)<=tolerance){
          min=Math.min(current,other);max=Math.max(current,other);
          break outer;
        }
      }
    }
  }
  if(min===undefined||max===undefined)return {found:false as const,input,target,current,baseline,goal};
  const minimum=min,maximum=max;
  const success=(proposed: number,result: number)=>({found:true as const,input,target,current,baseline,goal,...(automatic?{minimum,maximum}:{}),proposed,result,residual:result-goal});
  let low=at(min), high=at(max);
  if (Math.abs(low-goal)<=tolerance) return success(min,low);
  if (Math.abs(high-goal)<=tolerance) return success(max,high);
  if (Math.sign(low-goal)===Math.sign(high-goal)) return {found:false as const,input,target,current,baseline,goal};
  for (let iteration=0;iteration<65;iteration++) {
    const mean: number=min/2+max/2;
    if (mean===min || mean===max) break;
    const result=at(mean);
    if (Math.abs(result-goal)<=tolerance) return success(mean,result);
    if (Math.sign(result-goal)===Math.sign(low-goal)) {min=mean;low=result}
    else {max=mean;high=result}
  }
  return {found:false as const,input,target,current,baseline,goal};
}
