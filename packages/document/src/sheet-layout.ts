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
import { itemAt } from '@mokrew/contracts/field-values';
export { isSheetPaperSize, sheetPaperDimensions, sheetPaperSizes } from './xlsx/paper.js';

export const sheetLimits = { rows: 1_048_576, columns: 16_384 };
export interface SheetLayout {
  defaultRowHeight?: number;
  defaultColumnWidth?: number;
  baseColumnWidth?: number;
  columnDigitWidth?: number;
  rows?: { row: number; height?: number; hidden?: boolean }[];
  columns?: readonly { min: number; max: number; width?: number; hidden?: boolean }[];
}
export type SheetMerge = { startRow: number; endRow: number; startColumn: number; endColumn: number;
  reference?: string; topLeftCell?: string };
export type SheetPaneName = 'topLeft' | 'topRight' | 'bottomLeft' | 'bottomRight';
export type SheetView = {
  rightToLeft?: boolean; showGridLines?: boolean; showRowColumnHeaders?: boolean; showFormulas?: boolean; showDataTypeIcons?: boolean;
  zoomScale?: number;
  topLeftCell?: string;
  pane?: { state?: string; xSplit?: number; ySplit?: number; topLeftCell?: string; activePane?: SheetPaneName };
  selections?: { pane?: SheetPaneName; activeCell?: string; activeCellId?:number; ranges?:readonly string[] }[];
};

export function sheetHiddenDimensions(layout: SheetLayout | undefined,
  start: {row:number;column:number}, end: {row:number;column:number}): {rows:number;columns:number} {
  const rows = layout?.rows?.filter(row => (row.hidden || row.height === 0) && row.row>=start.row && row.row<=end.row).length ?? 0;
  const columns = (layout?.columns ?? []).filter(column => column.hidden || column.width === 0).reduce((total,column) =>
    total + Math.max(0,Math.min(end.column,column.max)-Math.max(start.column,column.min)+1),0);
  return {rows,columns};
}

export function intersectsSheetMerge(merge: SheetMerge, top: number, left: number, bottom: number, right: number): boolean {
  return merge.startRow <= bottom && merge.endRow >= top && merge.startColumn <= right && merge.endColumn >= left;
}

type Interval = { first: number; last: number; size: number };

function dimension(count: number, normal: number, custom: Interval[]) {
  const blocks: (Interval & { offset: number })[] = [];
  let next = 1;
  let total = 0;
  function add(first: number, last: number, size: number): void {
    if (last < first) return;
    blocks.push({ first, last, size, offset: total });
    total += (last - first + 1) * size;
  }
  for (const range of custom.sort((a, b) => a.first - b.first)) {
    const first = Math.max(next, range.first);
    const last = Math.min(range.last, count);
    if (last < first) continue;
    add(next, first - 1, normal);
    add(first, last, range.size);
    next = last + 1;
  }
  add(next, count, normal);
  function offset(index: number): number {
    if (index <= 1) return 0;
    if (index > count) return total;
    let left = 0;
    let right = blocks.length - 1;
    while (left < right) {
      const middle = (left + right) >>> 1;
      if (itemAt(blocks, middle).last < index) left = middle + 1;
      else right = middle;
    }
    const block = itemAt(blocks, left);
    return block.offset + (index - block.first) * block.size;
  }
  function at(position: number): number {
    if (position >= total) return count;
    const target = Math.max(0, position);
    let left = 0;
    let right = blocks.length - 1;
    while (left < right) {
      const middle = (left + right) >>> 1;
      const block = itemAt(blocks, middle);
      if (block.offset + (block.last - block.first + 1) * block.size <= target) left = middle + 1;
      else right = middle;
    }
    const block = itemAt(blocks, left);
    let first = block.first;
    let last = block.last;
    // Use the same coordinates as offset(), including fractional row boundaries.
    while (first < last) {
      const middle = (first + last + 1) >>> 1;
      const start = block.offset + (middle - block.first) * block.size;
      if (start <= target) first = middle;
      else last = middle - 1;
    }
    return first;
  }
  function visibleSpans(first: number,last: number): {first:number;last:number}[] {
    const spans: {first:number;last:number}[] = [];
    for (const block of blocks) {
      if (block.last<first || !block.size) continue;
      if (block.first>last) break;
      const start = Math.max(first,block.first), end = Math.min(last,block.last);
      const previous = spans.at(-1);
      if (previous && previous.last+1===start) previous.last=end;
      else spans.push({first:start,last:end});
    }
    return spans;
  }
  return { total, offset, at, visibleSpans, size: (index: number) => offset(index + 1) - offset(index) };
}

export const sheetRowPixels = (height: number) => Math.max(0, Math.min(546, height * 4 / 3));
export const sheetRowPoints = (pixels: number) => Math.max(0, Math.min(409.5, pixels * 3 / 4));

// A stored SpreadsheetML width already includes its margin and gridline padding.
export function sheetColumnPixels(width: number, digitWidth: number): number {
  return Math.max(0, Math.floor((256 * width + Math.floor(128 / digitWidth)) * digitWidth / 256));
}
export function sheetColumnWidth(pixels: number, digitWidth: number): number {
  const units = Math.ceil(Math.round(pixels) * 256 / digitWidth - Math.floor(128 / digitWidth));
  return Math.min(255, Math.max(0, units / 256));
}
export function sheetAxes(layout: SheetLayout = {}, rowCount = sheetLimits.rows, columnCount = sheetLimits.columns) {
  const digit = layout.columnDigitWidth ?? 7;
  const rowDefault = sheetRowPixels(layout.defaultRowHeight ?? 15);
  const normalWidth = layout.defaultColumnWidth ?? Math.floor(((layout.baseColumnWidth ?? 8) + 5 / digit) * 256) / 256;
  const columnDefault = sheetColumnPixels(normalWidth, digit);
  return {
    rows: dimension(rowCount, rowDefault, (layout.rows ?? []).map(item => ({
      first: item.row, last: item.row, size: item.hidden ? 0 : item.height === undefined ? rowDefault : sheetRowPixels(item.height),
    }))),
    columns: dimension(columnCount, columnDefault, (layout.columns ?? []).map(item => ({
      first: item.min, last: item.max, size: item.hidden ? 0 : item.width === undefined ? columnDefault : sheetColumnPixels(item.width, digit),
    }))),
  };
}

export function sheetColumn(index: number): string {
  let result = '';
  while (index > 0) {
    index--;
    result = String.fromCharCode(65 + index % 26) + result;
    index = Math.floor(index / 26);
  }
  return result;
}

export function sheetAddress(address: string): { row: number; column: number } | undefined {
  const match = /^\$?([a-z]{1,3})\$?([1-9]\d*)$/i.exec(address.trim());
  if (!match) return undefined;
  const row = Number(match[2]);
  const column = [...itemAt(match, 1).toUpperCase()].reduce((value, character) => value * 26 + character.charCodeAt(0) - 64, 0);
  if (row <= sheetLimits.rows && column <= sheetLimits.columns) return { row, column };
  return undefined;
}

export function sheetSplitPanes(view: SheetView | undefined, axes: ReturnType<typeof sheetAxes>) {
  const pane = view?.pane;
  const scrollable = pane?.state === 'split';
  // Ordinary split sizes are twips; frozen panes use row and column counts.
  const x = scrollable ? Math.max(0, pane.xSplit ?? 0) / 15 : 0;
  const y = scrollable ? Math.max(0, pane.ySplit ?? 0) / 15 : 0;
  const first = sheetAddress(view?.topLeftCell ?? '') ?? { row: 1, column: 1 };
  const second = sheetAddress(pane?.topLeftCell ?? '') ?? {
    row: axes.rows.at(axes.rows.offset(first.row) + y),
    column: axes.columns.at(axes.columns.offset(first.column) + x),
  };
  const names = [['topLeft', 'topRight'], ['bottomLeft', 'bottomRight']] as const;
  const bands = (size: number): (0 | 1)[] => size > 0 ? [0, 1] : [0];
  const panes = bands(y).flatMap(rowBand => bands(x).map(columnBand => ({
    name: names[rowBand][columnBand], rowBand, columnBand,
    row: rowBand ? second.row : first.row,
    column: columnBand ? second.column : first.column,
  })));
  return { x, y, panes, activePane: panes.find(item => item.name === pane?.activePane) ?? itemAt(panes, 0) };
}

export function sheetRange(reference: string) {
  const value = reference.trim().replace(/^=/u, '');
  const split = value.lastIndexOf('!');
  const name = split < 0 ? undefined : value.slice(0, split);
  const sheet = name?.startsWith("'") && name.endsWith("'") ? name.slice(1, -1).replace(/''/gu, "'") : name;
  if (sheet !== undefined && (!sheet || /[:\[\]]/u.test(sheet))) return;
  const addresses = value.slice(split + 1).split(':');
  if (addresses.length > 2) return;
  const start = sheetAddress(itemAt(addresses, 0));
  const end = addresses.length === 1 ? start : sheetAddress(itemAt(addresses, 1));
  if (start && end && end.column >= start.column && end.row >= start.row) return { sheet, start, end };
  return undefined;
}

export function sheetRangeAxis({start,end}: Pick<NonNullable<ReturnType<typeof sheetRange>>,'start'|'end'>): 'row'|'column'|undefined {
  const allRows = start.row===1 && end.row===sheetLimits.rows;
  const allColumns = start.column===1 && end.column===sheetLimits.columns;
  if (allColumns && !allRows) return 'row';
  if (allRows && !allColumns) return 'column';
  return undefined;
}

/** Resolve a zero-based point on one local row or column. A named range,
 * external workbook or two-dimensional block has no unambiguous point. */
export function sheetSeriesCell(area: ReturnType<typeof sheetRange>, point: number) {
  if (!area?.sheet || !Number.isSafeInteger(point) || point < 0) return;
  const { sheet, start, end } = area;
  const rows = end.row - start.row, columns = end.column - start.column;
  if ((rows && columns) || point > rows + columns) return;
  return { sheet, reference: sheetColumn(start.column + (columns ? point : 0)) + (start.row + (rows ? point : 0)) };
}

export type SheetProtectionRanges = readonly { ranges: readonly string[]; verifier?: unknown; securityDescriptors?: readonly string[] }[];

export function sheetCellWritable(protectedSheet: boolean, ranges: SheetProtectionRanges, row: number, column: number, locked = true): boolean {
  if (!protectedSheet || !locked) return true;
  return ranges.some(entry => !entry.verifier && !entry.securityDescriptors?.length && entry.ranges.some(reference => {
    const bounds = sheetRange(reference);
    return bounds && row >= bounds.start.row && row <= bounds.end.row && column >= bounds.start.column && column <= bounds.end.column;
  }));
}


export type SheetPageBoundary = {
  axis: 'row' | 'column';
  position: number;
  start: number;
  stop: number;
  manual: boolean;
};

export type SheetPrintPage = { number: number; top: number; bottom: number; left: number; right: number };

type DrawingPoint = {row?:number; column?:number; rowOffset?:number; columnOffset?:number};
type DrawingAnchor = {kind?:string; from?:DrawingPoint; to?:DrawingPoint; x?:number; y?:number; width?:number; height?:number};
type FrozenAxes = {row:number;column:number};
type LayoutAxes = ReturnType<typeof sheetAxes>;
const distance=(value:unknown)=>typeof value==='number' && Number.isFinite(value)?value:0;

export function sheetDrawingBox(axes:LayoutAxes, anchor:DrawingAnchor, frozen:FrozenAxes={row:0,column:0}) {
  const position=(point?:DrawingPoint)=>({
    x:axes.columns.offset(distance(point?.column)||1)+distance(point?.columnOffset),
    y:axes.rows.offset(distance(point?.row)||1)+distance(point?.rowOffset),
  });
  const start=anchor.kind==='absolute'?{x:distance(anchor.x),y:distance(anchor.y)}:position(anchor.from);
  const end=position(anchor.to);
  const width=anchor.kind==='twoCell'?end.x-start.x:distance(anchor.width);
  const height=anchor.kind==='twoCell'?end.y-start.y:distance(anchor.height);
  return {start,width,height,fixedRow:frozen.row>0 && start.y<axes.rows.offset(frozen.row+1),
    fixedColumn:frozen.column>0 && start.x<axes.columns.offset(frozen.column+1)};
}

export type SheetDrawingViewport = {zoom:number; width:number; height:number; scrollX:number; scrollY:number;
  frozen:FrozenAxes; rightToLeft?:boolean};

// CSS pixels relative to the grid content area. Scroll offsets are in unscaled
// sheet units. Invert rotation around the same center as the drawing layer.
export function sheetDrawingHit(axes:LayoutAxes,anchor:DrawingAnchor,rotation:number,
    viewport:SheetDrawingViewport,point:{x:number;y:number}) {
  const {zoom,width,height,frozen,scrollX,scrollY,rightToLeft}=viewport;
  if (![zoom,width,height,scrollX,scrollY,point.x,point.y,rotation].every(Number.isFinite)
    || zoom<=0 || width<=0 || height<=0 || scrollX<0 || scrollY<0
    || !Number.isInteger(frozen.row) || !Number.isInteger(frozen.column) || frozen.row<0 || frozen.column<0
    || frozen.row>sheetLimits.rows || frozen.column>sheetLimits.columns) throw new RangeError('Invalid drawing viewport');
  if(point.x<0 || point.y<0 || point.x>=width || point.y>=height) return;
  const box=sheetDrawingBox(axes,anchor,frozen);
  const x=(rightToLeft?width-point.x:point.x)/zoom, y=point.y/zoom;
  if (!box.fixedColumn && x<axes.columns.offset(frozen.column+1)
    || !box.fixedRow && y<axes.rows.offset(frozen.row+1)) return;
  const w=Math.max(18,box.width||280), h=Math.max(18,box.height||170);
  const dx=x+(box.fixedColumn?0:scrollX)-box.start.x-w/2;
  const dy=y+(box.fixedRow?0:scrollY)-box.start.y-h/2;
  const angle=(rightToLeft?-1:1)*rotation*Math.PI/180;
  const localX=dx*Math.cos(angle)+dy*Math.sin(angle)+w/2;
  const localY=dy*Math.cos(angle)-dx*Math.sin(angle)+h/2;
  if (localX<0 || localX>=w || localY<0 || localY>=h) return;
  return {localX,localY,column:axes.columns.at(box.start.x),row:axes.rows.at(box.start.y),
    fixedRow:box.fixedRow,fixedColumn:box.fixedColumn};
}
