import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { roman } from '../spreadsheet/formulaAdditionalText.js';
import { xlsxDateTimeToSerial, xlsxSerialToDateTime } from '../spreadsheet/dateSerial.js';

type Address = { row: number; column: number };
type Range = NonNullable<ReturnType<typeof sheetRange>>;
type Cell = Address & { textKind?: string; rawValue?: unknown; value?: unknown; formula?: string; formulaBarValue?: string;
  occupied?: boolean; style?: DocumentFields; temporal?: { kind: string } };
type Row = { index: number; cells: Cell[] };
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
const repeat = (index: number, start: number, length: number) => start + ((index-start)%length+length)%length;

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
  const leap = year%4===0 && (year%100!==0 || year%400===0);
  const monthDays = [31,leap?29:28,31,30,31,30,31,31,30,31,30,31];
  return xlsxDateTimeToSerial({year,month,day:Math.min(date.day,monthDays[month-1]!)},dateSystem) + seed%1;
}

function cellAt(rows: ReadonlyMap<number, Row>, point: Address): Cell | undefined {
  return rows.get(point.row)?.cells.find(cell => cell.column === point.column);
}

function hasValue(cell: Cell | undefined): boolean {
  return Boolean(cell?.occupied || cell?.formula || cell?.rawValue !== undefined && cell.rawValue !== null && cell.rawValue !== '');
}

function downTo(rows: ReadonlyMap<number, Row>, source: Range): Range {
  const neighbors = [source.start.column-1,source.end.column+1].filter(column => column > 0);
  for (let row=source.end.row+1; row<=1_048_576; row++) {
    if (!neighbors.some(column => hasValue(cellAt(rows,{row,column})))) return { ...source,end:{ ...source.end,row:row-1 } };
    if (rows.get(row)?.cells.some(cell => cell.column >= source.start.column && cell.column <= source.end.column && hasValue(cell))) {
      return { ...source,end:{ ...source.end,row:row-1 } };
    }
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

function planGestureFill(rows: ReadonlyMap<number,Row>, sheet: string, source: Range, target: Range,
  visible: (row: number,column: number) => boolean, series: boolean, paste: 'all'|'formats'|'formulas'): DocumentFields[] {
  if (!covers(target,source.start) || !covers(target,source.end)) throw new RangeError('The original cells must be inside the fill range');
  const height = source.end.row-source.start.row+1;
  const width = source.end.column-source.start.column+1;
  const vertical = target.start.column === source.start.column && target.end.column === source.end.column;
  const seedAxis = vertical ? 'row' : 'column';
  const functions = new Map<number,ReturnType<typeof sequence>>();
  if (series) {
    for (let lane = source.start[vertical ? 'column' : 'row']; lane <= source.end[vertical ? 'column' : 'row']; lane++) {
      const seeds = Array.from({ length:vertical ? height : width }, (_,index) =>
        cellAt(rows,vertical ? {row:source.start.row+index,column:lane} : {row:lane,column:source.start.column+index}));
      functions.set(lane,sequence(seeds));
    }
  }
  const commands: DocumentFields[] = [];
  for (let row=target.start.row; row<=target.end.row; row++) for (let column=target.start.column; column<=target.end.column; column++) {
    const destination = {row,column};
    if (covers(source,destination) || !visible(row,column)) continue;
    const origin = {row:repeat(row,source.start.row,height),column:repeat(column,source.start.column,width)};
    const cell = ref(destination);
    commands.push({ kind:'sheet.copyCell',sourceSheetId:sheet,destinationSheetId:sheet,sourceCell:ref(origin),destinationCell:cell,paste });
    const value = functions.get(vertical ? column : row)?.(destination[seedAxis]-source.start[seedAxis]);
    if (typeof value === 'number' && !Number.isFinite(value)) throw new RangeError('The filled value exceeds the numeric range');
    if (value !== undefined && value !== cellAt(rows,origin)?.rawValue) commands.push({ kind:'sheet.setCell',sheet,cell,value });
    if (commands.length > 1_000) throw new RangeError('Worksheet fill exceeds the native transaction size');
  }
  return commands;
}

// Read from the current projected sheet. All changes are planned before
// dispatch so one undo also covers a run of propagated blanks.
type Value = string | number | boolean;
function fillValue(cell?: Cell): Value | undefined {
  if (!cell || !hasValue(cell) || cell.textKind === 'error') return;
  const value = cell.rawValue ?? cell.value;
  if (cell.textKind === 'number' && value !== '' && value != null && Number.isFinite(Number(value))) return Number(value);
  if (cell.textKind === 'boolean') return value === true || value === 1 || /^(?:1|TRUE)$/iu.test(String(value));
  if (!cell.formula && cell.textKind === 'text') return cell.formulaBarValue ?? String(value ?? '');
  return typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean' ? value : undefined;
}

function planLocalFill(rows: ReadonlyMap<number, Row>, sheet: string, target: Range,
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

export function planXlsxFill(rows: ReadonlyMap<number, Row>, axes: Layout, dateSystem: '1900'|'1904', request: DocumentFields) {
  const source = rangeOf(request.source ?? request.range);
  const target = request.doubleClick === true ? downTo(rows,source) : rangeOf(request.range);
  const sheet = request.sheet;
  if (typeof sheet !== 'string') throw new RangeError('Invalid worksheet');
  if (members(target)>1_000) throw new RangeError('Worksheet fill exceeds 1,000 cells');
  const visible = (row: number, column: number) => request.visibleOnly !== true
    || axes.rows.size(row)>0 && axes.columns.size(column)>0;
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
    return {range:ref(target.start)+':'+ref(target.end),commands:planGestureFill(rows,sheet,source,target,visible,series,paste)};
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
      style:{numberFormat:seed?.style?.numberFormat ?? 'yyyy/mm/dd'}});
    if (commands.length>1_000) throw new RangeError('Worksheet fill exceeds the native transaction size');
  }
  return {commands};
}
