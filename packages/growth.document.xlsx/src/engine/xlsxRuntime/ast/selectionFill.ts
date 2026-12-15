import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAxes, sheetColumn, sheetRange, type SheetLayout } from '@mokrew/document/sheet-layout';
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
    metadata?:unknown; content?:{kind:string;value?:unknown;iso?:string;index?:number;code?:string}})[];
  cellPresentations?:ReadonlyMap<string,{effectiveStyleIndex:number;resolvedStyle?:{numberFormat?:{code?:string}}}>;
};
type FillWorkbook = {
  worksheets:ReadonlyMap<string,FillSheet>; workbook:{properties:{dateSystem?:'1900'|'1904'}};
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
const covers = (range: Range, point: Address) => range.start.row <= point.row && range.start.column <= point.column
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
  const ordinal = (index:number) => positions.get(index)! - before;
  return {seeds,ordinal,at:(index:number)=>seeds[(ordinal(index)%seeds.length+seeds.length)%seeds.length]!};
}

function dateValue(seed: number, dateSystem: '1900'|'1904', step: number, unit: unknown): number {
  if (unit === 'day') return seed + step;
  if (unit === 'week') return seed + step*7;
  const date = xlsxSerialToDateTime(seed,dateSystem);
  if (date.kind !== 'calendar' && date.kind !== 'excel1900LeapDay') throw new RangeError('The initial cell does not contain a calendar date');
  const offset = unit === 'month' ? step : unit === 'year' ? step*12 : NaN;
  if (!Number.isSafeInteger(offset)) throw new RangeError('Invalid date fill unit');
  const months = date.year*12 + date.month - 1 + offset;
  const year = Math.floor(months/12);
  const month = months-year*12+1;
  const leap = year%4===0 && (year%100!==0 || year%400===0) || year===1900 && dateSystem==='1900';
  const monthDays = [31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
  return xlsxDateTimeToSerial({year,month,day:Math.min(date.day,monthDays[month-1]!)},dateSystem) + seed%1;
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
  if (raw.every(value => typeof value === 'number' && Number.isFinite(value))) {
    const values = raw as number[];
    const first = values[0]!;
    if (values.length === 1 && seeds[0]?.temporal?.kind === 'time') return;
    const step = values.length > 1 ? values[1]!-first : 1;
    if (values.every((value,index) => Math.abs(value-(first+index*step)) <= 1e-10*Math.max(1,Math.abs(value)))) {
      return index => Number((first+step*index).toPrecision(15));
    }
  }
  if (raw.every(value => typeof value === 'string')) {
    const matches = raw.map(value => /^(.*?)(\d+)$/u.exec(String(value)));
    const first = matches[0];
    if (!first || matches.some(match => !match || match[1] !== first[1])) return;
    const values = matches.map(match => Number(match![2]));
    const initial = values[0]!;
    const step = values.length > 1 ? values[1]!-initial : 1;
    if (values.every((value,index) => Number.isSafeInteger(value) && value === initial+index*step)) return index => {
      const value = initial+index*step;
      return first[1]! + (value < 0 ? '-' : '') + String(Math.abs(value)).padStart(first[2]!.length,'0');
    };
  }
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
  const sheet = typeof id==='string' ? ast.worksheets.get(id) : undefined;
  if (!sheet || sheet.opaqueSource) throw new Error('找不到可编辑的工作表');
  const area = rangeOf(request.doubleClick===true ? request.source ?? request.range : request.range);
  if (members(area)>1_000) throw new RangeError('Worksheet fill exceeds 1,000 cells');
  const dateSystem=ast.workbook.properties.dateSystem ?? '1900';
  const overrides:{range:Range;format:{source:string}}[] = sheetNumberFormatRanges(ast,id);
  const {columns}=sheetAxes({...sheet.format,columns:sheet.columnRanges,columnDigitWidth:ast.columnDigitWidth});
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
      const cell=sheet.cells[i]!;
      if (cell.row!==index || cell.column>area.end.column+1) break;
      const content=cell.content;
      const override=overrides.findLast(edit=>covers(edit.range,cell));
      const code=override?.format.source ?? sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.numberFormat?.code;
      const date=content?.kind==='date' && content.iso;
      const rawValue=content?.kind==='sharedString' ? ast.sharedStrings?.[content.index ?? -1]?.text :
        content?.kind==='inlineString' ? (content.value as {text:string}).text :
        content?.kind==='error' ? content.code : date ? xlsxIsoDateSerial(date,dateSystem) : content?.value;
      const textKind=date ? 'number' : ['inlineString','formulaString','sharedString'].includes(content?.kind ?? '') ? 'text' : content?.kind;
      const temporal=content?.kind==='number' && code ? xlsxCellDisplayPresentation(content,code,dateSystem).temporal : undefined;
      row.cells.push({row:index,column:cell.column,rawValue,textKind,temporal,
        occupied:Boolean(cell.formula || cell.formulaMembership || cell.metadata || content && content.kind!=='blank'),
        formula:cell.formula ? cell.formula.text || '=' : cell.formulaMembership ? '=' : undefined,
        style:{numberFormat:date && (!code || code==='General') ? 'yyyy/mm/dd' : code}});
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
