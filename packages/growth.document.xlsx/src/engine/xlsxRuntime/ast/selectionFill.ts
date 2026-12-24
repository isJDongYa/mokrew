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
import { omitUndefined, optionalField, numbers } from '@mokrew/contracts/field-values';
import { xlsxInlineText } from '../spreadsheet/richText.js';
import { itemAt } from '@mokrew/contracts/field-values';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAxes, sheetColumn, sheetLimits, sheetRange, type SheetLayout } from '@mokrew/document/sheet-layout';
import { cellOffset, rowOffset } from './gridIndex.js';
import { sheetNumberFormatRanges } from './numberFormatView.js';
import { xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';
import { roman } from '../spreadsheet/formulaAdditionalText.js';
import { xlsxDateTimeToSerial, xlsxIsoDateSerial, xlsxSerialToDateTime } from '../spreadsheet/dateSerial.js';

type Address = { row: number; column: number };
type Range = NonNullable<ReturnType<typeof sheetRange>>;
type Cell = Address & { textKind?: string; rawValue?: unknown; value?: unknown; formula?: string; formulaBarValue?: string;
  occupied?: boolean; style?: DocumentFields; temporal?: { kind: string } };
type Row = { index: number; cells: Cell[] };
type Rows = { get(index:number): Row | undefined };
type FillSheet = {
  opaqueSource?:boolean; format?:SheetLayout; columnRanges?:SheetLayout['columns'];
  rows:readonly {index:number;hidden?:boolean;height?:number}[];
  cells:readonly (Address & {reference:string; formula?:{text?:string;kind:string}; formulaMembership?:unknown;
    metadata?:unknown; content?: import('../spreadsheet/calculationTypes.js').CellContent})[];
  cellPresentations?:ReadonlyMap<string,{effectiveStyleIndex:number;resolvedStyle?:{numberFormat?:{code?:string}}}>;
};
type FillWorkbook = {
  worksheets:ReadonlyMap<string,FillSheet>; workbook:{sheets: readonly import('../spreadsheet/spreadsheetTypes.js').XlsxWorkbookSheetModel[];properties:{dateSystem:'1900'|'1904'}};
  sharedStrings?:readonly {text?:string}[]; columnDigitWidth:number;
};
type Axis = { size(index: number): number };
type Layout = { rows: Axis; columns: Axis };

function rangeOf(request: unknown): Range {
  const range = typeof request === 'string' ? sheetRange(request) : undefined;
  if (!range || range.sheet !== undefined) throw new RangeError('Invalid worksheet fill range');
  return range;
}
const ref = (point: Address) => sheetColumn(point.column) + point.row;
const covers = (range: Pick<Range,'start'|'end'>, point: Address) => range.start.row <= point.row && range.start.column <= point.column
  && range.end.row >= point.row && range.end.column >= point.column;
const members = (range: Range) => (range.end.row-range.start.row+1)*(range.end.column-range.start.column+1);
// Use visible ordinals for repetitions and sequences alike. Negative positions
// extend a seed backwards without wrapping at a hidden physical coordinate.
function fillAxis(first:number, last:number, start:number, end:number, visible:(index:number)=>boolean) {
  const positions = new Map<number,number>();
  const seeds:number[] = [];
  let before = 0;
  for (let i=first;i<=last;i++) {
    if (!visible(i)) continue;
    positions.set(i,positions.size);
    if (i<start) before++;
    else if (i<=end) seeds.push(i);
  }
  const ordinal = (index:number) => (positions.get(index)??index) - before;
  return {seeds,ordinal,at:(index:number)=>itemAt(seeds, (ordinal(index)%seeds.length+seeds.length)%seeds.length)};
}

function dateValue(seed: number, dateSystem: '1900'|'1904', step: number, unit: unknown): number {
  if (unit === 'day') return seed + step;
  if (unit === 'week') return seed + step*7;
  if (unit === 'weekday') {
    if (!Number.isSafeInteger(step)||Math.abs(step)>3000000)throw new RangeError('Invalid weekday offset');
    let day=Math.floor(seed),left=Math.abs(step);
    const advance=Math.sign(step);
    // 1900 serial 1 is Sunday under the spreadsheet leap-year convention.
    const weekday=()=>((day+(dateSystem==='1904'?5:6))%7+7)%7;
    while(left&&(weekday()===0||weekday()===6)){
      day+=advance;
      if(weekday()!==0&&weekday()!==6)left--;
    }
    day+=advance*7*Math.floor(left/5);
    left%=5;
    while(left){
      day+=advance;
      if(weekday()!==0&&weekday()!==6)left--;
    }
    return day+seed-Math.floor(seed);
  }
  const date = xlsxSerialToDateTime(seed,dateSystem);
  if (date.kind !== 'calendar' && date.kind !== 'excel1900LeapDay') throw new RangeError('The initial cell does not contain a calendar date');
  const offset = unit === 'month' ? step : unit === 'year' ? step*12 : NaN;
  if (!Number.isSafeInteger(offset)) throw new RangeError('Invalid date fill unit');
  const months = date.year*12 + date.month - 1 + offset;
  const year = Math.floor(months/12);
  const month = months-year*12+1;
  const leap = year%4===0 && (year%100!==0 || year%400===0) || year===1900 && dateSystem==='1900';
  const monthDays = [31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
  return xlsxDateTimeToSerial({year,month,day:Math.min(date.day,itemAt(monthDays, month-1))},dateSystem) + seed%1;
}

function cellAt(rows: Rows, point: Address): Cell | undefined {
  return rows.get(point.row)?.cells.find(cell => cell.column === point.column);
}

function hasValue(cell: Cell | undefined): boolean {
  return Boolean(cell?.occupied || cell?.formula || cell?.rawValue !== undefined && cell.rawValue !== null && cell.rawValue !== '');
}

function downTo(rows: Rows, source: Range): Range {
  const neighbors = [source.start.column-1,source.end.column+1].filter(column => column > 0);
  for (let row=source.end.row+1; row<=1_048_576; row++) {
    if (!neighbors.some(column => hasValue(cellAt(rows,{row,column})))) return { ...source,end:{ ...source.end,row:row-1 } };
    if (rows.get(row)?.cells.some(cell => cell.column >= source.start.column && cell.column <= source.end.column && hasValue(cell))) {
      return { ...source,end:{ ...source.end,row:row-1 } };
    }
    if ((row-source.start.row+1)*(source.end.column-source.start.column+1)>1_000)
      throw new RangeError('Worksheet fill exceeds 1,000 cells');
  }
  return { ...source,end:{ ...source.end,row:1_048_576 } };
}

function sequence(seeds: (Cell | undefined)[]): ((index: number) => number | string) | undefined {
  if (seeds.some(cell => !cell || cell.formula || cell.formulaBarValue?.startsWith('='))) return;
  const raw = seeds.map(cell => cell?.textKind === 'number' ? Number(cell.rawValue) : cell?.rawValue);
  if (numbers(raw)) {
    const values = raw;
    const first = itemAt(values, 0);
    if (values.length === 1 && seeds[0]?.temporal?.kind === 'time') return;
    const step = values.length > 1 ? itemAt(values, 1)-first : 1;
    if (values.every((value,index) => Math.abs(value-(first+index*step)) <= 1e-10*Math.max(1,Math.abs(value)))) {
      return index => Number((first+step*index).toPrecision(15));
    }
  }
  if (raw.every(value => typeof value === 'string')) {
    const matches = raw.map(value => /^(.*?)(\d+)$/u.exec(String(value)));
    const first = matches[0];
    if (!first || matches.some(match => !match || match[1] !== first[1])) return;
    const values = matches.map(match => Number(match?.[2]));
    const initial = itemAt(values, 0);
    const step = values.length > 1 ? itemAt(values, 1)-initial : 1;
    if (values.every((value,index) => Number.isSafeInteger(value) && value === initial+index*step)) return index => {
      const value = initial+index*step;
      return itemAt(first,1) + (value < 0 ? '-' : '') + String(Math.abs(value)).padStart(itemAt(first,2).length,'0');
    };
  }
  return undefined;
}

function planGestureFill(rows: Rows, sheet: string, source: Range, target: Range,
  visibleRow: (row:number)=>boolean, visibleColumn:(column:number)=>boolean, series: boolean, paste: 'all'|'formats'|'formulas'): DocumentFields[] {
  if (!covers(target,source.start) || !covers(target,source.end)) throw new RangeError('The original cells must be inside the fill range');
  const vertical = target.start.column === source.start.column && target.end.column === source.end.column;
  const rowOrder=fillAxis(target.start.row,target.end.row,source.start.row,source.end.row,visibleRow);
  const columnOrder=fillAxis(target.start.column,target.end.column,source.start.column,source.end.column,visibleColumn);
  if (!rowOrder.seeds.length || !columnOrder.seeds.length) return [];
  const functions = new Map<number,ReturnType<typeof sequence>>();
  if (series) {
    for (const lane of vertical ? columnOrder.seeds : rowOrder.seeds) {
      const seeds = (vertical ? rowOrder : columnOrder).seeds.map(index =>
        cellAt(rows,vertical ? {row:index,column:lane} : {row:lane,column:index}));
      functions.set(lane,sequence(seeds));
    }
  }
  const commands: DocumentFields[] = [];
  for (let row=target.start.row; row<=target.end.row; row++) for (let column=target.start.column; column<=target.end.column; column++) {
    const destination = {row,column};
    if (covers(source,destination) || !visibleRow(row) || !visibleColumn(column)) continue;
    const origin = {row:rowOrder.at(row),column:columnOrder.at(column)};
    const cell = ref(destination);
    commands.push({ kind:'sheet.copyCell',sourceSheetId:sheet,destinationSheetId:sheet,sourceCell:ref(origin),destinationCell:cell,paste });
    const value = functions.get(vertical ? column : row)?.(vertical ? rowOrder.ordinal(row) : columnOrder.ordinal(column));
    if (typeof value === 'number' && !Number.isFinite(value)) throw new RangeError('The filled value exceeds the numeric range');
    if (value !== undefined && value !== cellAt(rows,origin)?.rawValue) commands.push({ kind:'sheet.setCell',sheet,cell,value });
    if (commands.length > 1_000) throw new RangeError('Worksheet fill exceeds the native transaction size');
  }
  return commands;
}

type Visibility = (index:number)=>boolean;

// A one-row selection fills from its neighbour. A taller selection fills
// from the selected edge. The same rule, transposed, applies to columns.
function directionalFill(rows:Rows, sheet:string, target:Range, direction:unknown,
    visibleRow:Visibility, visibleColumn:Visibility) {
  if (!['down','up','left','right'].includes(String(direction))) throw new RangeError('Invalid fill direction');
  const vertical=direction==='down'||direction==='up';
  const axis=vertical?'row':'column';
  const isVisible=vertical?visibleRow:visibleColumn;
  const max=vertical?sheetLimits.rows:sheetLimits.columns;
  const reverse=direction==='up'||direction==='left';
  const delta=reverse?-1:1;
  let first=target.start[axis],last=target.end[axis];
  while(first<=last&&!isVisible(first))first++;
  while(last>=first&&!isVisible(last))last--;
  if(first>last)return [];
  let edge=reverse?last:first;
  if(first===last){
    do {edge-=delta} while(edge>=1&&edge<=max&&!isVisible(edge));
    if(edge<1||edge>max)return [];
  }
  const source={...target,start:{...target.start,[axis]:edge},end:{...target.end,[axis]:edge}};
  const envelope={...target,start:{...target.start,[axis]:Math.min(edge,first)},end:{...target.end,[axis]:Math.max(edge,last)}};
  return planGestureFill(rows,sheet,source,envelope,visibleRow,visibleColumn,false,'all');
}

function trendLine(samples:{x:number;y:number}[], growth:boolean) {
  if(samples.length<2||samples.some(p=>growth&&p.y<=0))
    throw new RangeError('预测趋势至少需要两个数值，等比趋势需要正数。');
  const count=samples.length;
  const mx=samples.reduce((sum,p)=>sum+p.x,0)/count;
  const y=(v:number)=>growth?Math.log(v):v;
  const my=samples.reduce((sum,p)=>sum+y(p.y),0)/count;
  const slope=samples.reduce((sum,p)=>sum+(p.x-mx)*(y(p.y)-my),0)/
    samples.reduce((sum,p)=>sum+(p.x-mx)**2,0);
  return (index:number)=>{
    const fitted=my+slope*(index-mx);
    return growth?Math.exp(fitted):fitted;
  };
}

// A lane is one row or column of the selected rectangle. Keep all writes
// in one AST transaction, including the date display format.
function seriesFill(rows:Rows,sheet:string,target:Range,dateSystem:'1900'|'1904',request:DocumentFields,
    visibleRow:Visibility,visibleColumn:Visibility) {
  const {mode,stop,trend,step,axis}=request;
  const automatic=mode==='auto';
  const growth=mode==='growth';
  const date=mode==='date';
  if(axis!=='row'&&axis!=='column')throw new RangeError('Invalid series axis');
  if(!automatic&&!growth&&!date&&mode!=='linear')throw new RangeError('Invalid worksheet series mode');
  if(trend!==undefined&&typeof trend!=='boolean'||trend&&(automatic||date))
    throw new TypeError('Invalid trend mode');
  if(stop!==undefined&&(typeof stop!=='number'||!Number.isFinite(stop)||automatic))
    throw new TypeError('Invalid series stop value');
  if(!automatic&&!trend&&(typeof step!=='number'||!Number.isFinite(step)||date&&!Number.isSafeInteger(step)))
    throw new RangeError('请填写有效步长，日期序列的步长应为整数。');
  if(date&&!['day','weekday','week','month','year'].includes(String(request.unit)))
    throw new TypeError('Invalid date fill unit');
  const vertical=axis==='column';
  const along=vertical?'row':'column',across=vertical?'column':'row';
  const visible=vertical?visibleRow:visibleColumn;
  const limit=vertical?sheetLimits.rows:sheetLimits.columns;
  const single=target.start[along]===target.end[along];
  const expand=single&&typeof stop==='number';
  const maximum=expand?limit:target.end[along];
  const commands:DocumentFields[]=[];
  const preview:{cell:string;value:string|number}[]=[];
  let written=0;
  const push=(command:DocumentFields)=>{
    if(commands.length>=1000)throw new RangeError('Worksheet fill exceeds the native transaction size');
    commands.push(command);
  };
  for(let lane=target.start[across];lane<=target.end[across];lane++){
    if(!(vertical?visibleColumn:visibleRow)(lane))continue;
    const point=(i:number)=>vertical?{row:i,column:lane}:{row:lane,column:i};
    const indices:number[]=[];
    for(let i=target.start[along];i<=target.end[along];i++)if(visible(i))indices.push(i);
    if(!indices.length)continue;
    const seedAt=itemAt(indices, 0);
    const seed=cellAt(rows,point(seedAt));
    if(automatic){
      const cells:(Cell|undefined)[]=[];
      for(const pos of indices){
        const c=cellAt(rows,point(pos));
        if(!hasValue(c))break;
        cells.push(c);
      }
      if(!cells.length||cells.length===indices.length)continue;
      const line={...target,start:point(seedAt),end:point(itemAt(indices,indices.length-1))};
      const source={...line,end:point(itemAt(indices, cells.length-1))};
      const fill=planGestureFill(rows,sheet,source,line,visibleRow,visibleColumn,true,'all');
      for(const command of fill){
        push(command);
        if(command.kind==='sheet.copyCell')written++;
        if(command.kind==='sheet.setCell'&&preview.length<6)preview.push({cell:String(command.cell),value:String(command.value)});
      }
      continue;
    }
    const initial=fillValue(seed);
    if(typeof initial!=='number'){
      if(!hasValue(seed)&&target.start[across]!==target.end[across])continue;
      throw new RangeError('每行或每列的首格需要是数值或日期。');
    }
    const fit=trend?trendLine(indices.flatMap((v,x)=>{
      const y=fillValue(cellAt(rows,point(v)));
      return typeof y==='number'?[{x,y}]:[];
    }),growth):undefined;
    const amount=typeof step==='number'?step:1;
    const nth=(n:number)=>fit?fit(n):date?dateValue(initial,dateSystem,amount*n,request.unit)
      :growth?initial*amount**n:initial+amount*n;
    const first=nth(1);
    if(expand&&(first===initial||growth&&!fit&&amount<=0||growth&&stop===0))
      throw new RangeError('当前步长无法到达终止值，请更改步长或选择有限区域。');
    const ascending=first>=initial;
    let index=0;
    for(let i=seedAt+1;i<=maximum;i++){
      if(!visible(i))continue;
      const raw=nth(++index);
      if(!Number.isFinite(raw))throw new RangeError('The filled value exceeds the numeric range');
      const value=Number(raw.toPrecision(15));
      if(typeof stop==='number'&&(ascending?value>stop:value<stop))break;
      if(date)xlsxSerialToDateTime(value,dateSystem);
      const cell=ref(point(i));
      push({kind:'sheet.setCell',sheet,cell,value});
      if(date)push({kind:'sheet.setRangeStyle',sheetId:sheet,range:cell,
        style:{numberFormat:seed?.style?.numberFormat==='General'?'yyyy/mm/dd':seed?.style?.numberFormat??'yyyy/mm/dd'}});
      written++;
      if(preview.length<6)preview.push({cell,value});
      if(stop===value)break;
    }
  }
  return {commands,preview,written};
}

// Plan all changes before dispatch so one undo also covers propagated blanks.
type Value = string | number | boolean;
function fillValue(cell?: Cell): Value | undefined {
  if (!cell || !hasValue(cell) || cell.textKind === 'error') return;
  const value = cell.rawValue ?? cell.value;
  if (cell.textKind === 'number' && value !== '' && value != null && Number.isFinite(Number(value))) return Number(value);
  if (cell.textKind === 'boolean') return value === true || value === 1 || /^(?:1|TRUE)$/iu.test(String(value));
  if (!cell.formula && cell.textKind === 'text') return cell.formulaBarValue ?? String(value ?? '');
  return typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean' ? value : undefined;
}

function planLocalFill(rows: Rows, sheet: string, target: Range,
    visible: (row:number,column:number)=>boolean, request: DocumentFields): DocumentFields[] {
  const {mode,series,direction,operation,constant,text} = request;
  const changes: DocumentFields[] = [];
  const {start,end} = target;
  const set = (row:number,column:number,value:Value) => changes.push({kind:'sheet.setCell',sheet,cell:ref({row,column}),value});
  if (mode === 'blanks') {
    if (direction==='text') {
      if (typeof text !== 'string' || !text.length || text.length>32767) throw new RangeError('Invalid fill text');
      for (let row=start.row;row<=end.row;row++) for (let column=start.column;column<=end.column;column++) {
        if (visible(row,column) && !hasValue(cellAt(rows,{row,column}))) set(row,column,text);
      }
      return changes;
    }
    if (!['above','below','left','right'].includes(String(direction))) throw new RangeError('Invalid fill direction');
    const vertical = direction==='above' || direction==='below';
    const step = direction==='above' || direction==='left' ? 1 : -1;
    const from = vertical ? start.row : start.column;
    const to = vertical ? end.row : end.column;
    for (let line=vertical?start.column:start.row;line<=(vertical?end.column:end.row);line++) {
      const point = (i:number) => vertical ? {row:i,column:line} : {row:line,column:i};
      const first = step>0 ? from : to;
      const previous = point(first-step);
      let carry = previous.row>0 && previous.column>0 && visible(previous.row,previous.column)
        ? fillValue(cellAt(rows,previous)) : undefined;
      for (let i=first;i>=from && i<=to;i+=step) {
        const {row,column}=point(i);
        if (!visible(row,column)) continue;
        const cell=cellAt(rows,{row,column});
        if (hasValue(cell)) carry=fillValue(cell);
        else if (carry!==undefined) set(row,column,carry);
      }
    }
    return changes;
  }
  if (mode==='ordinal') {
    if (!['numeric','alphabetic','roman'].includes(String(series))) throw new RangeError('Invalid ordinal series');
  } else if (!['add','subtract','multiply','divide'].includes(String(operation))
    || typeof constant!=='number' || !Number.isFinite(constant) || operation==='divide' && constant===0) {
    throw new RangeError('Invalid arithmetic operation or constant');
  }
  let ordinal=0;
  for (let row=start.row;row<=end.row;row++) for (let column=start.column;column<=end.column;column++) {
    if (!visible(row,column)) continue;
    if (mode==='ordinal') {
      ordinal++;
      set(row,column,series==='roman' ? roman(ordinal,0) : series==='alphabetic' ? sheetColumn(ordinal) : ordinal);
      continue;
    }
    const cell=cellAt(rows,{row,column});
    if (cell?.formula || cell?.textKind!=='number') continue;
    const value=fillValue(cell);
    if (typeof value!=='number') continue;
    const n=Number(constant);
    const result=operation==='add'?value+n:operation==='subtract'?value-n:operation==='multiply'?value*n:value/n;
    if (!Number.isFinite(result)) throw new RangeError('Arithmetic result is outside the numeric range');
    if (result!==value) set(row,column,Number(result.toPrecision(15)));
  }
  return changes;
}

// Resolve only the requested rectangle, plus its immediate neighbours for
// double-click and blank filling. This query also works with preview disabled.
export function planXlsxAstFill(ast:FillWorkbook, request:DocumentFields) {
  const id = request.sheet;
  if(typeof id!=='string') throw new Error('找不到可编辑的工作表');
  const sheet = ast.worksheets.get(id);
  if (!sheet || sheet.opaqueSource) throw new Error('找不到可编辑的工作表');
  const area = rangeOf(request.doubleClick===true ? request.source ?? request.range : request.range);
  if (members(area)>1_000) throw new RangeError('Worksheet fill exceeds 1,000 cells');
  const dateSystem=ast.workbook.properties.dateSystem ?? '1900';
  const overrides = sheetNumberFormatRanges(ast,id);
  const {columns}=sheetAxes({...sheet.format,...optionalField('columns', sheet.columnRanges),columnDigitWidth:ast.columnDigitWidth});
  const axes = {columns,rows:{size(index:number) {
    const row=sheet.rows[rowOffset(sheet.rows,index)];
    return row?.index===index ? row.hidden ? 0 : row.height ?? sheet.format?.defaultRowHeight ?? 15 :
      sheet.format?.defaultRowHeight ?? 15;
  }}};
  const cache=new Map<number,Row>();
  const rows = {get(index:number) {
    if (cache.has(index)) return cache.get(index);
    const row:Row={index,cells:[]};
    const start={row:index,column:Math.max(1,area.start.column-1)};
    for (let i=cellOffset(sheet.cells,start);i<sheet.cells.length;i++) {
      const cell=itemAt(sheet.cells, i);
      if (cell.row!==index || cell.column>area.end.column+1) break;
      const content=cell.content;
      const override=overrides.findLast(edit=>covers(edit.range,cell));
      const code=override?.format.source ?? sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.numberFormat?.code;
      const date=content?.kind==='date' && content.iso;
      const rawValue=content?.kind==='sharedString' ? ast.sharedStrings?.[content.index ?? -1]?.text :
        content?.kind==='inlineString' ? xlsxInlineText(content.value) :
        content?.kind==='error' ? content.code : date ? xlsxIsoDateSerial(date,dateSystem) : content && 'value' in content ? content.value : undefined;
      const textKind=date ? 'number' : ['inlineString','formulaString','sharedString'].includes(content?.kind ?? '') ? 'text' : content?.kind;
      const temporal=content?.kind==='number' && code ? xlsxCellDisplayPresentation(content,code,dateSystem).temporal : undefined;
      row.cells.push(omitUndefined({row:index,column:cell.column,rawValue,textKind,temporal,
        occupied:Boolean(cell.formula || cell.formulaMembership || cell.metadata || content && content.kind!=='blank'),
        formula:cell.formula ? cell.formula.text || '=' : cell.formulaMembership ? '=' : undefined,
        style:{numberFormat:date && (!code || code==='General') ? 'yyyy/mm/dd' : code}}));
    }
    cache.set(index,row);
    return row;
  }};
  return planXlsxFill(rows,axes,dateSystem,request);
}

export function planXlsxFill(rows: Rows, axes: Layout, dateSystem: '1900'|'1904', request: DocumentFields) {
  const source = rangeOf(request.source ?? request.range);
  const target = request.doubleClick === true ? downTo(rows,source) : rangeOf(request.range);
  const sheet = request.sheet;
  if (typeof sheet !== 'string') throw new RangeError('Invalid worksheet');
  if (members(target)>1_000) throw new RangeError('Worksheet fill exceeds 1,000 cells');
  const visibleRow = (row:number) => request.visibleOnly!==true || axes.rows.size(row)>0;
  const visibleColumn = (column:number) => request.visibleOnly!==true || axes.columns.size(column)>0;
  const visible = (row:number,column:number) => visibleRow(row) && visibleColumn(column);
  const commands: DocumentFields[] = [];
  const mode = request.mode;
  if (mode === 'ordinal' || mode === 'blanks' || mode === 'constant') {
    return { range:ref(target.start)+':'+ref(target.end), commands:planLocalFill(rows,sheet,target,visible,request) };
  }
  if (mode==='direction')return {commands:directionalFill(rows,sheet,target,request.direction,visibleRow,visibleColumn)};
  if (request.axis!==undefined)return seriesFill(rows,sheet,target,dateSystem,request,visibleRow,visibleColumn);
  if (mode === 'shrink') {
    if (members(source)>1_000 || ref(source.start)!==ref(target.start) || !covers(source,target.end)
      || source.end.row!==target.end.row && source.end.column!==target.end.column) {
      throw new RangeError('The retained cells must be a leading part of the fill selection');
    }
    for (let row=source.start.row; row<=source.end.row; row++) for (let column=source.start.column; column<=source.end.column; column++) {
      const cell = {row,column};
      if (!covers(target,cell) && visible(row,column) && hasValue(cellAt(rows,cell))) {
        commands.push({kind:'sheet.setCell',sheet,cell:ref(cell),value:null});
      }
    }
    return {range:ref(target.start)+':'+ref(target.end),commands};
  }
  if (mode === 'repeat' || mode === 'series' || mode === 'formats' || mode === 'unformatted') {
    const paste = mode === 'formats' ? 'formats' : mode === 'unformatted' ? 'formulas' : 'all';
    const series = mode === 'series' || mode === 'unformatted' && request.sequence === true;
    return {range:ref(target.start)+':'+ref(target.end),commands:planGestureFill(rows,sheet,source,target,visibleRow,visibleColumn,series,paste)};
  }
  if (!['linear','growth','date'].includes(String(mode))) throw new RangeError('Invalid worksheet series mode');
  if (target.start.row !== target.end.row && target.start.column !== target.end.column) throw new RangeError('Select a single row or column for a series');
  const seed = rows.get(target.start.row)?.cells.find(cell=>cell.column===target.start.column);
  const start = seed?.textKind === 'number' || typeof seed?.rawValue === 'number' ? Number(seed?.rawValue) : NaN;
  const step = request.step;
  if (typeof step !== 'number' || !Number.isFinite(step) || !Number.isFinite(start)
      || mode === 'date' && !Number.isSafeInteger(step)) throw new RangeError('A series requires a numeric starting value and valid step');
  let position = 0;
  for (let row=target.start.row;row<=target.end.row;row++) for(let column=target.start.column;column<=target.end.column;column++){
    if (row===target.start.row && column===target.start.column || !visible(row,column)) continue;
    position++;
    const value = mode === 'linear' ? start+step*position : mode === 'growth' ? start*step**position
      : dateValue(start,dateSystem,step*position,request.unit);
    if (!Number.isFinite(value)) throw new RangeError('The filled value exceeds the numeric range');
    if (mode==='date') xlsxSerialToDateTime(value,dateSystem);
    const cell = ref({row,column});
    commands.push({kind:'sheet.setCell',sheet,cell,value});
    if (mode==='date') commands.push({kind:'sheet.setRangeStyle',sheetId:sheet,range:cell,
      style:{numberFormat:seed?.style?.numberFormat==='General' ? 'yyyy/mm/dd' : seed?.style?.numberFormat ?? 'yyyy/mm/dd'}});
    if (commands.length>1_000) throw new RangeError('Worksheet fill exceeds the native transaction size');
  }
  return {commands};
}
