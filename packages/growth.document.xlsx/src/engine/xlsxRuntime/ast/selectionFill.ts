import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { xlsxDateTimeToSerial, xlsxSerialToDateTime } from '../spreadsheet/dateSerial.js';

type Address = { row: number; column: number };
type Range = NonNullable<ReturnType<typeof sheetRange>>;
type Cell = Address & { textKind?: string; rawValue?: unknown; style?: DocumentFields };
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

export function planXlsxFill(rows: ReadonlyMap<number, Row>, axes: Layout, dateSystem: '1900'|'1904', request: DocumentFields) {
  const target = rangeOf(request.range);
  const source = rangeOf(request.source ?? request.range);
  const sheet = request.sheet;
  if (typeof sheet !== 'string') throw new RangeError('Invalid worksheet');
  if (members(target)>1_000) throw new RangeError('Worksheet fill exceeds 1,000 cells');
  const visible = (row: number, column: number) => request.visibleOnly !== true
    || axes.rows.size(row)>0 && axes.columns.size(column)>0;
  const commands: DocumentFields[] = [];
  const mode = request.mode;
  if (mode === 'repeat') {
    if (!covers(target,source.start) || !covers(target,source.end)) throw new RangeError('The original cells must be inside the fill range');
    const height = source.end.row-source.start.row+1;
    const width = source.end.column-source.start.column+1;
    for (let row=target.start.row;row<=target.end.row;row++) for(let column=target.start.column;column<=target.end.column;column++){
      const destination = {row,column};
      if (covers(source,destination) || !visible(row,column)) continue;
      const origin = {row:repeat(row,source.start.row,height),column:repeat(column,source.start.column,width)};
      commands.push({kind:'sheet.copyCell',sourceSheetId:sheet,destinationSheetId:sheet,sourceCell:ref(origin),destinationCell:ref(destination),paste:'all'});
    }
    return {commands};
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
