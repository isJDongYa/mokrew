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
import { isList } from '../spreadsheet/array.js';
import { NumericSum } from './accumulator.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetColumn, sheetLimits, sheetRange, sheetRangeAxis } from '@mokrew/document/sheet-layout';
import { previewCellStyle } from '../spreadsheet/cellPresentation.js';
import { subtractXlsxRectangle } from '../spreadsheet/rangeMoveRules.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';

type Range = NonNullable<ReturnType<typeof sheetRange>>;
type Rectangle = Pick<Range,'start'|'end'>;
type Value = { calculationIssue?:unknown;row: number; column: number; occupied?: boolean; formula?: string; textKind?: string; value?: unknown; rawValue?: unknown };
type Row = { index: number; cells: Value[] };
type Axis = { size(index: number): number; at(distance: number): number; offset(index: number): number;
  visibleSpans(first:number,last:number): {first:number;last:number}[] };
type SheetAxes = { rows: Axis; columns: Axis };
type StyleSheet = {
  rows: readonly { index:number; styleIndex?:number; customFormat?:boolean }[];
  columnRanges?: readonly { min:number; max:number; styleIndex?:number }[];
  cells: readonly { reference:string; row:number; column:number }[];
  cellPresentations?: ReadonlyMap<string,{ effectiveStyleIndex:number }>;
};
const inheritedColumnStyles = new WeakMap<StyleSheet,Int32Array>();

export function selectionRanges(value: unknown): Range[] {
  if (!isList(value) || !value.length || value.length > 64) throw new RangeError('Invalid spreadsheet selection');
  return value.map(ref => {
    const range = typeof ref === 'string' ? sheetRange(ref) : undefined;
    if (!range || range.sheet !== undefined) throw new RangeError('Invalid spreadsheet selection range');
    return range;
  });
}

function occupied(cell: Value): boolean {
  return cell.occupied === true || cell.formula !== undefined || cell.value !== undefined && cell.value !== '';
}

// Both follow-up actions are resolved from the live snapshot, including
// occupied cells beyond the virtualized grid. Never expand a blank match.
export function xlsxPainterTargets(rows:readonly Row[],request:DocumentFields):{ranges:string[]} {
  const at=typeof request.cell==='string'?sheetAddress(request.cell):undefined;
  if (!at || request.mode!=='below'&&request.mode!=='equal') throw new RangeError('无效的格式刷目标。');
  const valueAt=(row:Row|undefined)=>row?.cells.find(cell=>cell.column===at.column && occupied(cell));
  const source=valueAt(rows.find(row=>row.index===at.row));
  const key=(cell:Value)=>JSON.stringify([cell.textKind,cell.rawValue??cell.value]);
  const result:{column:number;start:number;end:number}[]=[];
  let count=0;
  const add=(row:number,column:number)=>{
    if (++count>20000) throw new RangeError('格式刷目标超过 20000 格，请缩小范围。');
    const prior=result.at(-1);
    if(prior?.column===column && prior.end+1===row) prior.end=row;
    else result.push({column,start:row,end:row});
    if(result.length>64) throw new RangeError('格式刷目标超过 64 个区域，请缩小范围。');
  };
  if(request.mode==='below') {
    let next=at.row+1;
    for (const row of rows) {
      if (row.index<next) continue;
      if (row.index!==next || !valueAt(row)) break;
      add(row.index,at.column);next++;
    }
  } else if (source && !source.calculationIssue && (source.rawValue??source.value)!=='') {
    const match=key(source);
    const targets=new Map<number,number[]>();
    let matches=0;
    for (const row of rows) for (const cell of row.cells) {
      if (!occupied(cell) || cell.calculationIssue || (cell.column===at.column&&row.index===at.row) || key(cell)!==match) continue;
      if (++matches>20000) throw new RangeError('格式刷目标超过 20000 格，请缩小范围。');
      const list=targets.get(cell.column)??[];
      list.push(row.index);targets.set(cell.column,list);
    }
    for (const [column,indices] of targets) for (const row of indices) add(row,column);
  }
  return {ranges:result.map(({column,start,end})=>sheetColumn(column)+start+(start===end?'':':'+sheetColumn(column)+end))};
}

/** Distinct existing text for the cell menu. This is independent of a validation rule. */
export function xlsxColumnEntries(rows:readonly Row[], request:DocumentFields, tables:readonly {range?:string;headerRowCount?:number;totalsRowCount?:number;totalsRowShown?:boolean}[]) {
  const cell=typeof request.cell==='string'?sheetAddress(request.cell):undefined;
  if(!cell)throw new RangeError('Invalid cell address');
  const {row,column}=cell;
  const entries=new Map<number,string>();
  let first=1,last:number=sheetLimits.rows;
  let contained=false;
  for(const table of tables){

    const area=table.range&&sheetRange(table.range);
    if(!area || row<area.start.row || row>area.end.row || column<area.start.column || column>area.end.column)continue;
    first=area.start.row+(table.headerRowCount??1);
    last=area.end.row-(table.totalsRowShown?table.totalsRowCount??1:0);
    contained=true;
    break;
  }
  for(const source of rows) {
    if(source.index<first)continue;
    if(source.index>last)break;
    const item=source.cells.find(c=>c.column===column);
    if(!item||!occupied(item))continue;
    entries.set(source.index,!item.formula&&item.textKind==='text'?String(item.rawValue??item.value??''):'');
  }
  if(!contained){
    first=last=row;
    while(entries.has(first-1))first--;
    while(entries.has(last+1))last++;
  }
  const names=new Set<string>();
  for(const [index,value] of entries)if(index>=first&&index<=last&&value.trim())names.add(value);
  return {entries:[...names].sort(new Intl.Collator(request.english?'en':'zh-CN').compare)};
}

export function suggestXlsxSelectionRange(rows: readonly Row[], request: DocumentFields, authoredRanges: readonly unknown[]): {
  range?: string; expanded?: string;
} {
  const [selected, ...rest] = selectionRanges(request.ranges);
  if (!selected || rest.length) return {};
  const cell = typeof request.cell === 'string' ? sheetAddress(request.cell) : undefined;
  if (!cell) return {};
  const wholeColumn = selected.start.row === 1 && selected.end.row === sheetLimits.rows;
  const serialize = (start: Range['start'], end: Range['end']) => {
    const first = sheetColumn(start.column) + start.row;
    const last = sheetColumn(end.column) + end.row;
    return first === last ? first : first + ':' + last;
  };
  const result = (start: Range['start'], end: Range['end']) => {
    const range = serialize({ ...selected.start, row: wholeColumn ? start.row : selected.start.row },
      { ...selected.end, row: wholeColumn ? end.row : selected.end.row });
    const expanded = serialize(start, end);
    return { range, ...(expanded !== range && {expanded}) };
  };
  // Sorting an entire column from the Data menu includes blank leading
  // rows. The explicit range tool still offers the authored filter block.
  if (wholeColumn && request.sortDialog === true) {
    const occupiedColumns = new Map<number,number>();
    for (const row of rows) for (const value of row.cells) {
      if (occupied(value)) occupiedColumns.set(value.column,Math.max(row.index,occupiedColumns.get(value.column)??0));
    }
    let left=selected.start.column, right=selected.end.column, bottom=0;
    for (const [column,last] of occupiedColumns) {
      if(column>=left&&column<=right)bottom=Math.max(bottom,last);
    }
    if(!bottom)return {};
    while(left>1&&occupiedColumns.has(left-1))left--;
    while(right<sheetLimits.columns&&occupiedColumns.has(right+1))right++;
    let end=bottom;
    for(const [column,last] of occupiedColumns)if(column>=left&&column<=right)end=Math.max(end,last);
    const range=serialize(selected.start,{column:selected.end.column,row:bottom});
    const expanded=serialize({row:1,column:left},{row:end,column:right});
    return {range,...optionalField('expanded', expanded===range?undefined:expanded)};
  }
  const authored = authoredRanges.flatMap(reference => {
    const candidate = typeof reference === 'string' ? sheetRange(reference) : undefined;
    return candidate && candidate.start.column <= selected.start.column && candidate.end.column >= selected.end.column ? [candidate] : [];
  });
  const region = authored.find(candidate => wholeColumn ? candidate.start.row <= cell.row && candidate.end.row >= cell.row
    : candidate.start.row <= selected.start.row && candidate.end.row >= selected.end.row)
    ?? (wholeColumn && authored.length === 1 ? authored[0] : undefined);
  if (region) return result(region.start, region.end);

  const columnsByRow = new Map<number, number[]>();
  const rowsByColumn = new Map<number, number[]>();
  for (const row of rows) for (const value of row.cells) {
    if (!occupied(value)) continue;
    const columns = columnsByRow.get(row.index) ?? [];
    const rowsForColumn = rowsByColumn.get(value.column) ?? [];
    columns.push(value.column);
    rowsForColumn.push(row.index);
    columnsByRow.set(row.index, columns);
    rowsByColumn.set(value.column, rowsForColumn);
  }
  const intersects = (indices: number[] | undefined, first: number, last: number) => indices?.some(index => index >= first && index <= last);
  const matchingRows = [...columnsByRow].filter(([, columns]) => intersects(columns, selected.start.column, selected.end.column))
    .map(([row]) => row);
  const nearest = wholeColumn ? matchingRows.reduce<number | undefined>((best, row) =>
    best === undefined || Math.abs(cell.row - row) < Math.abs(cell.row - best) ? row : best, undefined) : undefined;
  const start = { ...selected.start, row: nearest ?? selected.start.row };
  const end = { ...selected.end, row: nearest ?? selected.end.row };
  if (!matchingRows.some(row => row >= start.row && row <= end.row)) return {};
  let moved: boolean;
  do {
    moved = false;
    if (intersects(columnsByRow.get(start.row - 1), start.column, end.column)) { start.row--; moved = true }
    if (intersects(columnsByRow.get(end.row + 1), start.column, end.column)) { end.row++; moved = true }
    if (intersects(rowsByColumn.get(start.column - 1), start.row, end.row)) { start.column--; moved = true }
    if (intersects(rowsByColumn.get(end.column + 1), start.row, end.row)) { end.column++; moved = true }
  } while (moved);
  return result(start, end);
}

export function xlsxSelectionDataEdge(rows: readonly Row[], axes: SheetAxes, request: DocumentFields): { cell?: string } {
  const cell = typeof request.cell === 'string' ? sheetAddress(request.cell) : undefined;
  const vertical = request.axis === 'row';
  const direction = request.direction === -1 ? -1 : 1;
  if (!cell || !vertical && request.axis !== 'column') return {};
  const axis = vertical ? axes.rows : axes.columns;
  const origin = vertical ? cell.row : cell.column;
  const limit = vertical ? sheetLimits.rows : sheetLimits.columns;
  const adjacent = (index: number) => direction > 0
    ? axis.at(axis.offset(index + 1))
    : axis.at(Math.max(0, axis.offset(index) - 0.001));
  const indices = vertical
    ? rows.filter(row => row.cells.some(value => value.column === cell.column && occupied(value))).map(row => row.index)
    : (rows.find(row => row.index === cell.row)?.cells ?? []).filter(occupied).map(value => value.column);
  const candidates = indices.filter(index => direction * (index - origin) > 0 && axis.size(index) > 0)
    .sort((left, right) => direction * (left - right));
  let destination = candidates[0] ?? axis.at(direction > 0 ? Math.max(0, axis.offset(limit + 1) - 0.001) : 0);
  if (indices.includes(origin) && candidates[0] === adjacent(origin)) {
    for (const candidate of candidates.slice(1)) {
      if (candidate !== adjacent(destination)) break;
      destination = candidate;
    }
  }
  return { cell: vertical ? sheetColumn(cell.column) + destination : sheetColumn(destination) + cell.row };
}

export function xlsxSelectionTransferConflicts(rows: readonly Row[], request: DocumentFields) {
  const [source, destination] = selectionRanges([request.source, request.destination]);
  if (!source || !destination) return { count: 0 };
  const within = (cell: Value, range: Range) => cell.row >= range.start.row && cell.row <= range.end.row
    && cell.column >= range.start.column && cell.column <= range.end.column;
  let count = 0;
  for (const row of rows) {
    if (row.index < destination.start.row) continue;
    if (row.index > destination.end.row) break;
    for (const cell of row.cells) {
      if (within(cell, destination) && occupied(cell) && (request.copy === true || !within(cell, source))) count++;
    }
  }
  return { count };
}

export function summarizeXlsxSelection(rows: readonly Row[], request: DocumentFields, manual=false, axes?:SheetAxes) {
  let unavailable=0, cachedCount=0;
  let minimum=Infinity,maximum=-Infinity;
  const cached=new NumericSum();
  const ranges = selectionRanges(request.ranges);
  const first = Math.min(...ranges.map(range => range.start.row));
  const last = Math.max(...ranges.map(range => range.end.row));
  let count = 0;
  let numeric = 0;
  const accumulator = new NumericSum();
  for (const row of rows) {
    if (row.index < first) continue;
    if (row.index > last) break;
    if (axes && axes.rows.size(row.index)===0) continue;
    const relevant = ranges.filter(range => row.index >= range.start.row && row.index <= range.end.row);
    if (!relevant.length) continue;
    for (const cell of row.cells) {
      if (!occupied(cell)||axes?.columns.size(cell.column)===0) continue;
      if (!relevant.some(range => cell.column >= range.start.column && cell.column <= range.end.column)) continue;
      count++;
      const raw = cell.rawValue;
      const value = typeof raw === 'number' ? raw : cell.textKind === 'number' && typeof raw === 'string' && raw.length ? Number(raw) : NaN;
      if(cell.calculationIssue || (manual&&cell.formula)){
        unavailable++;
        if (request.windowed && Number.isFinite(value)) { cached.add(value);cachedCount++ }
        continue;
      }
      if (!Number.isFinite(value)) continue;
      numeric++;
      if(request.extrema===true){minimum=Math.min(minimum,value);maximum=Math.max(maximum,value)}
      accumulator.add(value);
    }
  }
  const total = accumulator.total();
  return { count, numeric, ...(request.extrema===true&&numeric>0&&{minimum,maximum}), ...(request.windowed===true && {sumComponents:accumulator.components()}), ...(cachedCount && {cachedCount,cachedSum:cached.total()}),...(unavailable && {unavailable}),sum: Number.isFinite(total) ? total : undefined,
    average: numeric && Number.isFinite(total) ? total / numeric : undefined };
}

function styleIndexesForSelection(sheet:StyleSheet,ranges:readonly Rectangle[]): number[] {
  if (!ranges.length) return [];
  const weights = new Map<number,number>();
  const count = (style:number,amount:number) => weights.set(style,(weights.get(style) ?? 0)+amount);
  let columnStyles = inheritedColumnStyles.get(sheet);
  if (!columnStyles) {
    columnStyles = new Int32Array(sheetLimits.columns+1).fill(-1);
    for (const {min,max,styleIndex} of sheet.columnRanges ?? []) {
      for (let column=min;column<=max;column++) if (columnStyles[column]===-1) columnStyles[column] = styleIndex ?? 0;
    }
    inheritedColumnStyles.set(sheet,columnStyles);
  }
  const rowStyles = new Map<number,number>();
    for (const row of sheet.rows) if (row.customFormat && row.styleIndex!==undefined) rowStyles.set(row.index,row.styleIndex);
  for (const {start,end} of ranges) {
    let inheritedRows = end.row-start.row+1;
    const width = end.column-start.column+1;
    for (const [row,style] of rowStyles) if (row>=start.row && row<=end.row) {
      count(style,width);
      inheritedRows--;
    }
    if (inheritedRows) for (let column=start.column;column<=end.column;column++) {
      count(Math.max(0,columnStyles[column] ?? 0),inheritedRows);
    }
  }
  for (const {row,column,reference} of sheet.cells) {
    const style = sheet.cellPresentations?.get(reference)?.effectiveStyleIndex;
    if (style===undefined) continue;
    const inherited = rowStyles.get(row) ?? Math.max(0,columnStyles[column] ?? 0);
    if (style===inherited) continue;
    const selected = ranges.filter(({start,end})=>row>=start.row && row<=end.row && column>=start.column && column<=end.column).length;
    if (selected) { count(inherited,-selected); count(style,selected) }
  }
  return [...weights].filter(([,amount])=>amount>0).map(([index])=>index);
}

export function summarizeXlsxSelectionStyles(sheet: StyleSheet, request: DocumentFields,
  styles: Parameters<typeof resolveXlsxStyle>[0], theme: Parameters<typeof resolveXlsxStyle>[1],
  numberFormats:readonly {range:Rectangle;format:{source:string}}[]): string[] {
  const ranges = selectionRanges(request.ranges);
  const only=ranges.length===1 ? ranges[0] : undefined;
  if (only && only.start.row===only.end.row && only.start.column===only.end.column) return [];
  const indexes = styleIndexesForSelection(sheet,ranges);
  const describe = (index:number) => {
    const resolved = resolveXlsxStyle(styles,theme,index);
    const paint = previewCellStyle(resolved,undefined);
    return {
      locked:resolved.protection?.locked!==false, hidden:resolved.protection?.hidden===true,
      bold:resolved.font.bold===true, italic:resolved.font.italic===true,
      underline:resolved.font.underline ?? 'none', fontFamily:paint.fontFamily, fontSize:paint.fontSize,
      strike:!!resolved.font.strike,verticalAlign:paint.verticalAlign??'bottom',indent:paint.indent??0,
      alignment:resolved.alignment.horizontal ?? 'general', wrap:paint.whiteSpace==='pre-wrap',
      numberFormat:paint.numberFormat, namedStyle:paint.namedStyle, color:JSON.stringify(paint.fontColorSource),
      fill:JSON.stringify(['backgroundColor' in paint ? paint.backgroundColor : undefined,'backgroundImage' in paint ? paint.backgroundImage : undefined,paint.fillColorSource]),
      border:JSON.stringify([paint.borderLeft,paint.borderTop,paint.borderRight,paint.borderBottom,paint.diagonalBorder]),
    };
  };
  const mixed = new Set<string>();
  let first: ReturnType<typeof describe> | undefined;
  for (const index of indexes) {
    const style = describe(index);
    if (!first) { first = style; continue }
    const fieldOfStyle = (field:string):field is keyof typeof style => Object.hasOwn(style,field);
    for (const field of Object.keys(style).filter(fieldOfStyle)) {
      if (first[field]!==style[field]) mixed.add(field);
    }
  }
  if (numberFormats.length) {
    const formats = new Set<string>();
    let remaining: Rectangle[] = ranges;
    for (const {range,format} of numberFormats.toReversed()) {
      remaining = remaining.flatMap(area=>{
        const pieces = subtractXlsxRectangle(area,range);
        if (pieces.length!==1 || pieces[0]!==area) formats.add(format.source);
        return pieces;
      });
      if (!remaining.length || formats.size>1) break;
    }
    if (formats.size===1) for (const index of styleIndexesForSelection(sheet,remaining)) {
      formats.add(resolveXlsxStyle(styles,theme,index).numberFormat.code);
      if (formats.size>1) break;
    }
    if (formats.size>1) mixed.add('numberFormat');
    else if (formats.size===1) mixed.delete('numberFormat');
  }
  return [...mixed];
}

export function locateXlsxSelection(rows: readonly Row[], axes: SheetAxes, request: DocumentFields) {
  const mode = request.mode;
  if (!['data','constants','formulas','blanks','visible','different-row','different-column'].includes(String(mode))) throw new RangeError('Invalid worksheet selection condition');
  const result: Range[] = [];
  const types=isList(request.valueTypes)?request.valueTypes:request.valueType?[request.valueType]:[];
  if(types.some(type=>typeof type!=='string'||!['number','text','boolean','error'].includes(type)))throw new RangeError('Invalid selection value type');
  const different=mode==='different-row'||mode==='different-column';
  const origin=typeof request.basis==='string'?sheetAddress(request.basis):undefined;
  const values=new Map<string,Value>();
  if (different) for (const row of rows) for (const cell of row.cells) {
    if (occupied(cell)) values.set(sheetColumn(cell.column)+row.index,cell);
  }
  const latest = new Map<string,Range>();
  function add(firstRow:number,lastRow:number,firstColumn:number,lastColumn:number): void {
    if (firstRow>lastRow || firstColumn>lastColumn || result.length>64) return;
    const span = firstColumn+':'+lastColumn;
    const previous = latest.get(span);
    if (previous && previous.end.row+1===firstRow) { previous.end.row=lastRow; return }
    const range = {sheet:undefined,start:{row:firstRow,column:firstColumn},end:{row:lastRow,column:lastColumn}};
    result.push(range);
    latest.set(span,range);
  }
  for (const {start,end} of selectionRanges(request.ranges)) {
    if (result.length>64) break;
    if (different) {
      if ((end.row-start.row+1)*(end.column-start.column+1)>100000) return {ranges:[],tooMany:true};
      const at=(r:number,c:number)=>{
        const value=values.get(sheetColumn(c)+r);
        return value?JSON.stringify([value.textKind,value.rawValue??value.value]):'';
      };
      for(let r=start.row;r<=end.row&&result.length<=64;r++) {
        let first=0;
        for(let c=start.column;c<=end.column+1;c++) {
          const differentValue=c<=end.column && at(r,c)!==(mode==='different-row'?at(r,origin?.column??start.column):at(origin?.row??start.row,c));
          if (differentValue&&!first) first=c;
          if (!differentValue&&first) {add(r,r,first,c-1);first=0}
        }
      }
      continue;
    }
    if (mode==='visible') {
      const visibleRows = axes.rows.visibleSpans(start.row,end.row);
      const visibleColumns = axes.columns.visibleSpans(start.column,end.column);
      if (visibleRows.length*visibleColumns.length>64) return {ranges:[],tooMany:true};
      for (const row of visibleRows) for (const column of visibleColumns) add(row.first,row.last,column.first,column.last);
      continue;
    }
    let previousRow = start.row;
    for (const {index,cells} of rows) {
      if (index<start.row) continue;
      if (index>end.row || result.length>64) break;
      const columns = cells.filter(cell=>cell.column>=start.column && cell.column<=end.column && occupied(cell)
        && (mode==='blanks' || (mode==='data'||(mode==='formulas')===Boolean(cell.formula)) &&
          (!types.length || types.includes(cell.textKind==='date'?'number':cell.textKind)))).map(cell=>cell.column).sort((a,b)=>a-b);
      if (mode==='blanks') {
        add(previousRow,index-1,start.column,end.column);
        let first = start.column;
        for (const column of columns) {
          add(index,index,first,column-1);
          first=column+1;
        }
        add(index,index,first,end.column);
        previousRow=index+1;
      } else {
        for (let offset=0;offset<columns.length;) {
          const first = itemAt(columns, offset++);
          let last = first;
          while (columns[offset]===last+1) last=itemAt(columns, offset++);
          add(index,index,first,last);
        }
      }
    }
    if (mode==='blanks') add(previousRow,end.row,start.column,end.column);
  }
  const reference = ({row,column}: Range['start']) => sheetColumn(column)+row;
  return result.length>64 ? {ranges:[],tooMany:true} : {ranges:result.map(({start,end})=>{
    const first = reference(start), last = reference(end);
    return first===last ? first : first+':'+last;
  })};
}

function copyAxis(axis: Axis, start: number, end: number, includeHidden: boolean, limit: number): number[] {
  const selected: number[] = [];
  for (let index = start; index <= end;) {
    if (includeHidden || axis.size(index) > 0) {
      selected.push(index++);
      if (selected.length > limit) throw new RangeError('Spreadsheet selection is too large to copy');
    } else {
      const next = axis.at(axis.offset(index));
      if (next <= index || axis.size(next) === 0) break;
      index = next;
    }
  }
  return selected;
}

function tsvValue(value: unknown): string {
  if (typeof value !== 'string' && typeof value !== 'number' && typeof value !== 'boolean') return '';
  const text = String(value);
  return /["\t\n\r]/u.test(text) ? '"' + text.replace(/"/gu, '""') + '"' : text;
}

export function copyXlsxSelection(rows: ReadonlyMap<number, Row>, axes: { rows: Axis; columns: Axis }, request: DocumentFields) {
  const [range, ...remaining] = selectionRanges(request.ranges);
  if (!range || remaining.length) throw new RangeError('Copy requires one continuous spreadsheet selection');
  const limit = 200_000;
  const end = { ...range.end };
  const axis = request.trimAxisExtent===true ? sheetRangeAxis(range) : undefined;
  if (axis) {
    let last = 1;
    for (const [index,row] of rows) {
      if (index<range.start.row || index>range.end.row) continue;
      for (const cell of row.cells) {
        if (cell.column<range.start.column || cell.column>range.end.column || !occupied(cell)) continue;
        last = Math.max(last,axis==='row' ? cell.column : index);
      }
    }
    if (axis==='row') end.column = last;
    else end.row = last;
    if ((end.row-range.start.row+1)*(end.column-range.start.column+1)>limit) return {text:''};
  }
  const columns = copyAxis(axes.columns, range.start.column, end.column, request.includeHidden === true, limit);
  if (!columns.length) return { text: '' };
  const indexes = copyAxis(axes.rows, range.start.row, end.row, request.includeHidden === true, Math.floor(limit / columns.length));
  let length = 0;
  const lines = indexes.map(index => {
    const row = rows.get(index);
    const values = new Map(row?.cells.map(cell => [cell.column, tsvValue(cell.value)]));
    const line = columns.map(column => values.get(column) ?? '').join('\t');
    length += line.length + 1;
    if (length > 4_000_000) throw new RangeError('Spreadsheet clipboard text exceeds the size limit');
    return line;
  });
  return { text: lines.join('\n') };
}

type Edit = { kind: 'sheet.setCell'; sheet: string; cell: string; value: string | number };

export function planXlsxSelectionEdit(rows: ReadonlyMap<number, Row>, request: DocumentFields): { commands: Edit[]; skipped?:string[] } {
  const ranges = selectionRanges(request.ranges);
  const operation = request.operation;
  if (operation !== 'to-number' && operation !== 'to-text' && operation !== 'insert-text') throw new Error('Unknown spreadsheet selection operation');
  const sheet = request.sheet;
  if (typeof sheet !== 'string') throw new Error('Unknown worksheet');
  const commands: Edit[] = [];
  const skipped:string[]=[];
  const add = (row: number, column: number, value: Edit['value']) => {
    if (commands.length >= 1_000) throw new RangeError('Spreadsheet selection edit is limited to 1,000 changed cells');
    commands.push({kind:'sheet.setCell',sheet,cell:sheetColumn(column)+row,value});
  };
  if (operation === 'insert-text') {
    const text = request.text;
    if (typeof text !== 'string' || text.length === 0 || text.length > 32767) throw new RangeError('Invalid cell text');
    const placement = request.placement;
    if (!['replace','prepend','append'].includes(String(placement))) throw new Error('Unknown insertion placement');
    const visited = new Set<string>();
    for (const range of ranges) {
      const size = (range.end.row - range.start.row+1)*(range.end.column-range.start.column+1);
      if (size > 1_000) throw new RangeError('Spreadsheet selection edit is limited to 1,000 cells');
      for (let row=range.start.row;row<=range.end.row;row++) {
        const values = new Map(rows.get(row)?.cells.map(cell=>[cell.column,cell]));
        for (let column=range.start.column;column<=range.end.column;column++) {
          const id = row+':'+column;
          if (visited.has(id)) continue;
          visited.add(id);
          const cell = values.get(column);
          if (placement !== 'replace' && cell?.formula) continue;
          const previous = typeof cell?.value === 'string' || typeof cell?.value === 'number' ? String(cell.value) : '';
          const next = placement === 'append' ? previous+text : placement === 'prepend' ? text+previous : text;
          if (next.length > 32767) throw new RangeError('Resulting cell text is too long');
          if (next !== previous || cell?.textKind !== 'text') add(row,column,next);
        }
      }
    }
    return {commands};
  }
  const first = Math.min(...ranges.map(range=>range.start.row));
  const last = Math.max(...ranges.map(range=>range.end.row));
  for (const [index, row] of rows) {
    if (index < first) continue;
    if (index > last) break;
    const matches = ranges.filter(range=>index>=range.start.row && index<=range.end.row);
    if (!matches.length) continue;
    for (const cell of row.cells) {
      if (cell.formula || !matches.some(range=>cell.column>=range.start.column && cell.column<=range.end.column)) continue;
      if (operation === 'to-number' && cell.textKind === 'text' && typeof cell.value === 'string') {
        const textValue = cell.value.trim();
        const grouped = /^[+-]?\d{1,3}(,\d{3})+(?:\.\d+)?$/u.test(textValue);
        const lexical = grouped ? textValue.replaceAll(',','') : textValue;
        const parsed = Number(lexical);
        if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(lexical) && Number.isFinite(parsed)) add(index,cell.column,parsed);
        else skipped.push(sheetColumn(cell.column)+index);
      }
      if (operation === 'to-text' && (cell.textKind === 'number' || cell.textKind === 'date')
          && (typeof cell.value === 'number' || typeof cell.value === 'string')) {
        add(index,cell.column,String(cell.value));
      }
    }
  }
  return skipped.length?{commands,skipped}:{commands};
}
