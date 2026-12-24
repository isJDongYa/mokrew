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
import { shape, finite, optional, text, choice, list, isObject } from '@mokrew/contracts/response-checks';
import { itemAt } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import { cellAt, cellOffset, rowOffset } from './gridIndex.js';
import { manualCalculationPending, formulaIssue, formulaSnapshot } from '../spreadsheet/formulaSnapshot.js';
import type { XlsxFormulaEnvironment } from '../spreadsheet/formulaInformation.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import { translateXlsxFormulaA1References } from '../spreadsheet/formulaReferences.js';
import { tokenizeXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { resolveXlsxStyle, resolveXlsxTableStyle, tableStyleCascade } from '../spreadsheet/styles.js';
import { xlsxDateTimeToSerial } from '../spreadsheet/dateSerial.js';
import { xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';

type DateSystem = '1900' | '1904';
type Address = { row: number; column: number };
type Content = DocumentFields & { kind: string; index?: number; value?: unknown };
type SemanticCell = Address & { reference: string; content?: Content; formulaResultSource?:string;
  formulaMembership?:{masterCell:string}; formula?: { kind: string; text?: string } };
type Presentation = { effectiveStyleIndex?: number; resolvedStyle?: DocumentFields; displayValue?: unknown;
  temporal?: { kind?: string; value?: object } };
type ValidationRule = { id?:string;index?:number;uid?:string; ranges:readonly string[]; formula1?:string; formula2?:string };
type Rectangle = {start:Address;end:Address};
type Worksheet = { name?:string; opaqueSource?: boolean; cells: readonly SemanticCell[]; cellPresentations: ReadonlyMap<string,Presentation>;
  rows: readonly { index: number; styleIndex?: number; customFormat?: boolean }[]; columnRanges: readonly { min:number; max:number; styleIndex?:number }[];
  dataValidations?: readonly ValidationRule[]; tables?:readonly import('../spreadsheet/table.js').WorksheetTable[] };
type Workbook = { worksheets: ReadonlyMap<string,Worksheet & import('../spreadsheet/calculationTypes.js').CalculationSheet>;
  workbook: import('../spreadsheet/calculationTypes.js').CalendarWorkbook & { calculation?:{mode?:string;calculationCompleted?:boolean}; properties: { dateSystem: DateSystem } };
  textResources?: import('../spreadsheet/styles.js').StyleResources; sharedStrings: import('../spreadsheet/calculationTypes.js').StringTable;
  numberFormatRanges?: readonly {sheetId:string; range:{start:Address;end:Address};format:{source:string}}[] };
type TransferCell = Address & { tableStyle?:DocumentFields; unavailable?:string;content: Content; formula?: string; style: DocumentFields; date?: Parameters<typeof xlsxDateTimeToSerial>[0]; display?: string };
type Transfer = { start: Address; height: number; width: number; dateSystem: DateSystem; cells: TransferCell[]; validations?:readonly ValidationRule[] };

const transferAddress=shape<Address>({row:finite,column:finite});
const transferDate=shape<Parameters<typeof xlsxDateTimeToSerial>[0]>({
  year:finite,month:finite,day:finite,hour:optional(finite),minute:optional(finite),second:optional(finite),nanosecond:optional(finite),
});
const transferValidation=shape<ValidationRule>({
  id:optional(text),index:optional(finite),uid:optional(text),ranges:list(text),formula1:optional(text),formula2:optional(text),
});
function transferContent(value:unknown): value is Content {
  return isObject(value) && typeof value.kind==='string' && (value.index===undefined || finite(value.index));
}
const transferCell=shape<TransferCell>({
  row:finite,column:finite,content:transferContent,style:isObject,tableStyle:optional(isObject),
  formula:optional(text),unavailable:optional(text),date:optional(transferDate),display:optional(text),
});
const transfer=shape<Transfer>({
  start:transferAddress,height:finite,width:finite,dateSystem:choice('1900','1904'),
  cells:list(transferCell),validations:optional(list(transferValidation)),
});

const maximumCells = 500;
const reference = (row:number,column:number) => sheetColumn(column)+row;
const rectangleRef = ({start,end}:Rectangle) => {
  const first=reference(start.row,start.column),last=reference(end.row,end.column);
  return first===last ? first : first+':'+last;
};

function intersection(first:Rectangle,second:Rectangle): Rectangle | undefined {
  const start={row:Math.max(first.start.row,second.start.row),column:Math.max(first.start.column,second.start.column)};
  const end={row:Math.min(first.end.row,second.end.row),column:Math.min(first.end.column,second.end.column)};
  if (start.row<=end.row && start.column<=end.column) return {start,end};
  return undefined;
}

function subtract(range:Rectangle,cut:Rectangle): Rectangle[] {
  const overlap=intersection(range,cut);
  if (!overlap) return [range];
  const {start,end}=range;
  const first=overlap.start,last=overlap.end;
  const pieces:Rectangle[]=[];
  if (start.row<first.row) pieces.push({start,end:{row:first.row-1,column:end.column}});
  if (start.column<first.column) pieces.push({start:{row:first.row,column:start.column},end:{row:last.row,column:first.column-1}});
  if (last.column<end.column) pieces.push({start:{row:first.row,column:last.column+1},end:{row:last.row,column:end.column}});
  if (last.row<end.row) pieces.push({start:{row:last.row+1,column:start.column},end});
  return pieces;
}

function translateForeignFormula(formula:string,row:number,column:number):string {
  if (tokenizeXlsxFormula(formula).some(token=>'scope' in token && typeof object(token.scope).workbook==='string')) {
    throw new Error('跨工作簿粘贴无法保留此外部工作簿链接。可以选择粘贴数值。');
  }
  return translateXlsxFormulaA1References(formula,row,column);
}

function object(value: unknown): DocumentFields {
  return isObject(value) ? value : {};
}

function rgb(color: unknown): DocumentFields | undefined {
  const value = object(color).rgb;
  if (typeof value === 'string' && /^[0-9a-f]{8}$/iu.test(value)) return {kind:'rgb',rgb:value};
  return undefined;
}

export function xlsxPortableCellStyle(resolved: DocumentFields): DocumentFields {
  const font=object(resolved.font),fill=object(resolved.fill),border=object(resolved.border);
  const stops = isList(fill.stops) ? fill.stops.map(value=>{
    const stop=object(value);
    return {position:stop.position,color:rgb(stop.color)};
  }) : undefined;
  const sides = ['left','right','top','bottom','diagonal','vertical','horizontal','start','end'];
  const edges = Object.fromEntries(sides.flatMap(side=>{
    const edge = object(border[side]);
    return Object.keys(edge).length ? [[side,{...edge,color:rgb(edge.color)}]] : [];
  }));
  return {
    numberFormat: object(resolved.numberFormat).code ?? 'General',
    font: {...font,scheme:'none',color:rgb(font.color)},
    fill: {...fill,foreground:rgb(fill.foreground),background:rgb(fill.background),...(stops?{stops}:{})},
    border: {...border,...edges},
    alignment: object(resolved.alignment),
    protection: object(resolved.protection),
    quotePrefix: Boolean(resolved.quotePrefix), pivotButton:Boolean(resolved.pivotButton),
  };
}

type PasteWorkbook = Pick<Workbook,'workbook'|'sharedStrings'> & {
  worksheets:ReadonlyMap<string,import('../spreadsheet/calculationTypes.js').CalculationSheet & {name?:string}>;
};
function pasteIssue(ast:PasteWorkbook,sheetId:string,cell:SemanticCell,environment?:XlsxFormulaEnvironment) {
  if (!cell.formula && !cell.formulaMembership) return;
  const calculation = ast.workbook.calculation;
  if (manualCalculationPending(ast,calculation,sheetId)) return 'manual';
  const snapshot = formulaSnapshot(ast,environment);
  const key = sheetId+'!'+cell.reference;
  const issue = formulaIssue(snapshot,cell.formulaMembership ? sheetId+'!'+cell.formulaMembership.masterCell : key,ast.worksheets);
  if (issue) return issue.code;
  const cached = cell.content;
  if (!cached || cached.kind==='blank') return 'missing-result';
  // Reading a clipboard must not recalculate into the active revision. A local
  // result already belongs to that revision (including its volatile values).
  // For imported caches, compare both type and value before freezing a scalar.
  if (cell.formulaResultSource==='calculated') return;
  const result = snapshot.results.get(key);
  if (!result) return 'unverified-result';
  if (result.kind==='text') {
    const text = cached.kind==='inlineString' ? object(cached.value).text :
      cached.kind==='sharedString' ? object(ast.sharedStrings[cached.index ?? -1]).text :
      cached.kind==='formulaString' ? cached.value : undefined;
    return text===result.value ? undefined : 'stale-cache';
  }
  if (result.kind!==cached.kind || (result.kind==='error' ? result.code!==cached.code : result.value!==cached.value))
    return 'stale-cache';
  return undefined;
}
function unavailableValue(reference:string,reason:string) {
  const message=reason==='stale-cache' ? '公式缓存与当前计算结果不一致，请先重新计算' : '公式尚无可用的计算结果';
  return Object.assign(new Error(message+' · '+reference),{code:'XLSX_VALUE_UNAVAILABLE',cell:reference,reason});
}
export function assertXlsxPasteValues(ast:PasteWorkbook,sheetId:string,area:Rectangle,environment?:XlsxFormulaEnvironment) {
  const sheet=ast.worksheets.get(sheetId);
  if (!sheet || !area) return;
  for (let i=cellOffset(sheet.cells,area.start);i<sheet.cells.length;i++) {
    const cell=itemAt(sheet.cells, i);
    if (cell.row>area.end.row) break;
    if (cell.column<area.start.column || cell.column>area.end.column) continue;
    const error=pasteIssue(ast,sheetId,cell,environment);
    if (error) throw unavailableValue(cell.reference,error);
  }
}

export function readForeignClipboardSource(ast: Workbook, request: DocumentFields,environment?:XlsxFormulaEnvironment): Transfer | undefined {
  const sheet = typeof request.sheet === 'string' ? ast.worksheets.get(request.sheet) : undefined;
  const range = typeof request.range === 'string' ? sheetRange(request.range) : undefined;
  if (!sheet || sheet.opaqueSource || !range || range.sheet !== undefined) throw new RangeError('The copied worksheet range is unavailable');
  const {start,end}=range;
  const height=end.row-start.row+1,width=end.column-start.column+1;
  if (height*width>maximumCells) return;
  const rowFormats = new Map<number,number>();
  for (let index=rowOffset(sheet.rows,start.row);index<sheet.rows.length;index++) {
    const row=itemAt(sheet.rows, index);
    if (row.index>end.row) break;
    if (row.customFormat && row.styleIndex!==undefined) rowFormats.set(row.index,row.styleIndex);
  }
  const formats = ast.numberFormatRanges?.filter(range=>range.sheetId===request.sheet) ?? [];
  // An explicit keep-formatting paste outside a table should retain the
  // source bands and edge colors even though the grid no longer owns them.
  const resources=ast.textResources;
  const overlays = request.tableAppearance===true && resources?.styles ? (sheet.tables??[]).flatMap(table=>{
    const area=sheetRange(table.range);
    if (!area || !table.style || !intersection(area,range)) return [];
    const {styles,theme}=resources;
    const resolved=resolveXlsxTableStyle(styles,theme,table.style.name,false);
    if (!resolved) return [];
    const at=tableStyleCascade(styles,table,{startRow:area.start.row,startColumn:area.start.column,
      endRow:area.end.row,endColumn:area.end.column},resolved.regions);
    return [{area,at}];
  }) : [];
  const cells: TransferCell[]=[];
  for(let row=start.row;row<=end.row;row++) for(let column=start.column;column<=end.column;column++){
    const id=reference(row,column);
    const sourceCell=cellAt(sheet.cells,{row,column});
    const unavailable=sourceCell && pasteIssue(ast,String(request.sheet),sourceCell,environment);
    const paint=sheet.cellPresentations.get(id);
    const defaultStyle=()=>resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,rowFormats.get(row)
      ?? sheet.columnRanges.find(group=>column>=group.min && column<=group.max)?.styleIndex ?? 0);
    const native=sourceCell?.content;
    let content: Content = native ?? {kind:'blank'};
    if (native?.kind==='sharedString') {
      const value = ast.sharedStrings[native.index ?? -1];
      content=value ? {kind:'inlineString',value} : {kind:'blank'};
    }
    const table=overlays.find(({area})=>row>=area.start.row&&row<=area.end.row&&column>=area.start.column&&column<=area.end.column);
    const index=paint?.effectiveStyleIndex ?? rowFormats.get(row) ?? sheet.columnRanges.find(group=>column>=group.min && column<=group.max)?.styleIndex ?? 0;
    const patch=table?.at(row,column,index);
    const tableStyle=patch && Object.keys(patch).length ? patch : undefined;
    const style = xlsxPortableCellStyle(paint?.resolvedStyle ?? defaultStyle());
    const override = formats.findLast(({range})=>row>=range.start.row && row<=range.end.row && column>=range.start.column && column<=range.end.column);
    if (override) style.numberFormat = override.format.source;
    const {temporal,displayValue} = xlsxCellDisplayPresentation(content,typeof style.numberFormat==='string'?style.numberFormat:'General',ast.workbook.properties.dateSystem);
    const date = temporal && 'value' in temporal && (temporal.kind==='calendar' || temporal.kind==='excel1900LeapDay')
      ? ('year' in temporal.value ? temporal.value : undefined) : undefined;
    const display = typeof displayValue==='string' ? displayValue : undefined;
    cells.push({row,column,content,style,...(tableStyle?{tableStyle}:{}),...(unavailable ? {unavailable}:{}),
      ...(sourceCell?.formula?.kind==='normal' && sourceCell.formula.text ? {formula:sourceCell.formula.text} :
        sourceCell?.formula && request.includeFormulaKind===true ? {formulaKind:sourceCell.formula.kind} : {}),
      ...(date?{date}:{}),...(display?{display}:{})});
  }
  const validations = sheet.dataValidations?.filter(rule=>rule.ranges.some(ref=>intersection(range,parseXlsxCellRangeReference(ref))))
    .map(({id:_id,uid:_uid,index:_index,...rule})=>rule);
  return {start,width,height,cells,dateSystem:ast.workbook.properties.dateSystem,...(validations?.length?{validations}:{})};
}

function foreignValidationCommands(copied:Transfer,target:Address,sheet:string,destination:Worksheet,transpose:boolean,skipBlanks:boolean):DocumentFields[] {
  const shift = (point:Address):Address => {
    const row = point.row-copied.start.row,column=point.column-copied.start.column;
    return {row:target.row+(transpose?column:row),column:target.column+(transpose?row:column)};
  };
  const toTarget = ({start,end}:Rectangle):Rectangle => ({start:shift(start),end:shift(end)});
  const source = {start:copied.start,end:{row:copied.start.row+copied.height-1,column:copied.start.column+copied.width-1}};
  const copiedAreas = skipBlanks ? copied.cells.filter(cell=>cell.content.kind!=='blank'||cell.formula)
    .map(cell=>({start:cell,end:cell})) : [source];
  const destinations=copiedAreas.map(toTarget);
  const commands:DocumentFields[]=[];
  function edit(rule:ValidationRule,areas:Rectangle[],validationId?:string) {
    const {id:_id,index:_index,uid:_uid,formula1,formula2,...properties}=rule;
    const original = parseXlsxCellRangeReference(itemAt(rule.ranges, 0)).start;
    const first=itemAt(areas, 0).start;
    const translate=(formula:string)=>validationId ? translateXlsxFormulaA1References(formula,first.row-original.row,first.column-original.column)
      : translateForeignFormula(formula,first.row-original.row,first.column-original.column);
    commands.push({...properties,kind:'sheet.setDataValidation',sheetId:sheet,validationId,ranges:areas.map(rectangleRef),
      ...(formula1!==undefined ? {formula1:translate(formula1)} : {}),...(formula2!==undefined ? {formula2:translate(formula2)} : {})});
  }
  for (const rule of destination.dataValidations ?? []) {
    const existing=rule.ranges.map(ref=>parseXlsxCellRangeReference(ref));
    if (!destinations.some(area=>existing.some(box=>intersection(box,area)))) continue;
    const kept=destinations.reduce<Rectangle[]>((areas,cut)=>areas.flatMap(area=>subtract(area,cut)),existing);
    if (kept.length) edit(rule,kept,rule.id);
    else commands.push({kind:'sheet.deleteDataValidation',sheetId:sheet,validationId:rule.id});
  }
  for (const rule of copied.validations ?? []) {
    const boxes=rule.ranges.flatMap(ref=>{
      const range = parseXlsxCellRangeReference(ref);
      return copiedAreas.flatMap(area=>{
        const clip=intersection(range,area);
        return clip ? [toTarget(clip)] : [];
      });
    });
    if (boxes.length) edit(rule,boxes);
  }
  return commands;
}

function arithmeticOperand(content: Content | undefined, hasFormula: boolean): number | undefined {
  if ((!content || content.kind==='blank') && !hasFormula) return 0;
  if (content?.kind==='number' && typeof content.value==='number' && Number.isFinite(content.value)) return content.value;
  return undefined;
}

function applyArithmetic(operation: string, target: number, source: number): {kind:'number';value:number} | {kind:'error';code:string} {
  if (operation==='divide' && source===0) return {kind:'error',code:'#DIV/0!'};
  let result: number;
  switch (operation) {
    case 'add': result=target+source; break;
    case 'subtract': result=target-source; break;
    case 'multiply': result=target*source; break;
    default: result=target/source;
  }
  return Number.isFinite(result) ? {kind:'number',value:result} : {kind:'error',code:'#NUM!'};
}

export function planForeignClipboardPaste(dateSystem: DateSystem,request: DocumentFields,destination?: Worksheet) {
  const {mode}=request;
  if (!['all','values','formulas','formats','transpose','validation'].includes(String(mode))) throw new RangeError('Invalid cross-workbook paste mode');
  const target=typeof request.cell==='string' ? sheetAddress(request.cell):undefined;
  const sheet=request.sheet;
  const copied=request.source;
  if (!target || typeof sheet!=='string' || !transfer(copied)
    || [copied.height,copied.width,copied.start.row,copied.start.column].some(value=>!Number.isSafeInteger(value)||value<1)
    || copied.width*copied.height>maximumCells || copied.cells.length!==copied.width*copied.height) throw new RangeError('Invalid cross-workbook clipboard range');

  const transpose=mode==='transpose' || request.transpose===true;
  const skipBlanks=request.skipBlanks===true;
  const operation=request.operation;
  if (operation!==undefined && (typeof operation!=='string' || !['add','subtract','multiply','divide'].includes(operation)
    || mode!=='values' || !destination || destination.opaqueSource)) throw new RangeError('Invalid arithmetic paste destination');
  if (target.row+(transpose?copied.width:copied.height)-1>sheetLimits.rows
    || target.column+(transpose?copied.height:copied.width)-1>sheetLimits.columns) throw new RangeError('The pasted range exceeds worksheet bounds');
  if (mode==='validation') {
    if (!destination || destination.opaqueSource) throw new RangeError('Invalid validation paste destination');
    return {commands:foreignValidationCommands(copied,target,sheet,destination,transpose,skipBlanks)};
  }
  const destinations = (axis: 'rows'|'columns', value: unknown, count: number): number[] | undefined => {
    if (value === undefined) return;
    if (mode !== 'values' || transpose || !isList(value) || value.length !== count || !value.every(index=>typeof index==='number') || value.some((index,offset) =>
      !Number.isSafeInteger(index) || index < 1 || index > sheetLimits[axis] || offset>0 && index<=itemAt(value, offset-1))) {
      throw new RangeError('Invalid visible clipboard destination');
    }
    return [...value];
  };
  const rows = destinations('rows',request.rows,copied.height);
  const columns = destinations('columns',request.columns,copied.width);
  if (Boolean(rows) !== Boolean(columns)) throw new RangeError('Visible clipboard destinations require rows and columns');
  const values=mode!=='formats';
  const format=mode==='all'||mode==='formats'||mode==='transpose';
  const formulas=mode==='all'||mode==='formulas'||mode==='transpose';
  const targets = operation && destination ? new Map(destination.cells.filter(cell=>
    cell.row>=target.row && cell.row<target.row+(transpose?copied.width:copied.height)
    && cell.column>=target.column && cell.column<target.column+(transpose?copied.height:copied.width))
    .map(cell=>[cell.reference,cell])) : undefined;
  const commands:DocumentFields[]=[];
  for (const [index,cell] of copied.cells.entries()){
    const rowOffset=Math.floor(index/copied.width),columnOffset=index%copied.width;
    if(!cell||cell.row!==copied.start.row+rowOffset||cell.column!==copied.start.column+columnOffset
      || !cell.content||typeof cell.content.kind!=='string'||!cell.style||typeof cell.style!=='object') throw new RangeError('Invalid native clipboard cell');
    if (cell.unavailable && values && !(formulas && cell.formula)) throw unavailableValue(reference(cell.row,cell.column),cell.unavailable);
    if (skipBlanks && cell.content.kind==='blank' && !cell.formula) continue;
    const row=rows?.[rowOffset] ?? target.row+(transpose?columnOffset:rowOffset);
    const column=columns?.[columnOffset] ?? target.column+(transpose?rowOffset:columnOffset);
    const ref=reference(row,column);
    if(values){
      let content=cell.content;
      if(cell.date&&copied.dateSystem!==dateSystem){
        try {content={kind:'number',value:xlsxDateTimeToSerial(cell.date,dateSystem)}}
        catch {
          if(!cell.display) throw new RangeError('Clipboard date is outside the target workbook calendar');
          content={kind:'inlineString',value:{kind:'plain',text:cell.display}};
        }
      }
      const formula=typeof cell.formula==='string'&&formulas
        ? {kind:'normal',text:translateForeignFormula(cell.formula,row-cell.row,column-cell.column)} : undefined;
      if (operation) {
        const previous = targets?.get(ref);
        const base = arithmeticOperand(previous?.content,Boolean(previous?.formula));
        const operand = arithmeticOperand(content,Boolean(cell.formula));
        if (base===undefined || operand===undefined) continue;
        content = applyArithmetic(operation,base,operand);
      }
      if(content.kind==='formulaString'&&!formula) content={kind:'inlineString',value:{kind:'plain',text:String(content.value??'')}};
      commands.push({kind:'sheet.setTypedCell',sheetId:sheet,cell:ref,content,...(formula?{formula}:{})});
    }
    if(format) commands.push({kind:'sheet.setRangeStyle',sheetId:sheet,range:ref,style:cell.style,replace:true});
  }
  return {commands};
}
