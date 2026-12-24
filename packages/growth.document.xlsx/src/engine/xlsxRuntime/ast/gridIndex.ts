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
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';

// Grid rows and cells are ordered and unique (enforced by worksheetGridXml).
type Position = { row: number; column: number };
export function cellOffset(cells: readonly Position[], target: Position): number {
  let left = 0, right = cells.length;
  while (left < right) {
    const middle = (left + right) >>> 1;
    const cell = itemAt(cells, middle);
    if (cell.row < target.row || cell.row === target.row && cell.column < target.column) left = middle + 1;
    else right = middle;
  }
  return left;
}

export function cellAt<T extends Position>(cells:readonly T[], target:Position): T|undefined {
  const current = cells[cellOffset(cells,target)];
  return current?.row === target.row && current.column === target.column ? current : undefined;
}

export function rowOffset(rows: readonly {index:number}[], target:number) {
  let left = 0, right = rows.length;
  while (left < right) {
    const middle = (left + right) >>> 1;
    if (itemAt(rows, middle).index < target) left = middle + 1;
    else right = middle;
  }
  return left;
}

import { isGridVector } from './rowPages.js';

type Cell = Position & {formula?: {kind:string}};
const specialCells = new WeakMap<readonly Cell[],readonly number[]>();
export function groupedFormulas<T extends Cell>(cells: readonly T[]): readonly T[] {
  if (isGridVector(cells)) return [];
  let group = specialCells.get(cells);
  if (!group) {
    const indexes: number[] = [];
    for (const [index,cell] of cells.entries()) {
      if (cell.formula && cell.formula.kind !== 'normal') indexes.push(index);
    }
    group = indexes;
    if (Object.isFrozen(cells)) specialCells.set(cells,group);
  }
  return group.map(index=>itemAt(cells,index));
}

// Unmodified group anchors remain valid across scalar edits and normal re-evaluation.
export function inheritGroups(before: readonly Cell[], after: readonly Cell[]) {
  const group = specialCells.get(before);
  if (group && !group.length) specialCells.set(after,group);
}

// Excel's dimension includes materialized cells and the ends of merged ranges.
// Never expand an envelope (possibly the full sheet) into individual cells.
export function gridExtent(cells: readonly Position[], merges: readonly {reference:string}[]) {
  let minRow = Infinity, minColumn = Infinity, maxRow = 0, maxColumn = 0;
  function include({row,column}:Position) {
    minRow = Math.min(minRow,row);
    minColumn = Math.min(minColumn,column);
    maxRow = Math.max(maxRow,row);
    maxColumn = Math.max(maxColumn,column);
  }
  for (const cell of cells) include(cell);
  for (const merge of merges) {
    const {start,end} = parseXlsxCellRangeReference(merge.reference);
    include(start);
    include(end);
  }
  const startCell = !maxRow ? 'A1' : formatXlsxCellReference({row:minRow,column:minColumn});
  const endCell = !maxRow ? 'A1' : formatXlsxCellReference({row:maxRow,column:maxColumn});
  const reference = startCell === endCell ? startCell : startCell + ':' + endCell;
  return { dimension:Object.freeze({reference,startCell,endCell}), maxRow, maxColumn };
}

type PreviewCell = import('../spreadsheet/spreadsheetTypes.js').OfficeSpreadsheetCell |
  ReturnType<import('./rowPages.js').XlsxRowPages['preview']>[number]['cells'][number];
export type PreviewRow = {index:number;cells:PreviewCell[]};
export type RecordTable = Pick<import('../spreadsheet/table.js').WorksheetTable,'id'|'name'|'filter'|'sortState'|'range'>;
export type RecordPreview = {sheets:readonly {
  id:string;rows:readonly {index:number;cells:readonly PreviewCell[]}[];
  tables?:readonly RecordTable[];
}[]};
type GridRow = {
  index: number; styleIndex?: number; height?: number; dyDescent?: number;
  customFormat?: boolean; hidden?: boolean; customHeight?: boolean; outlineLevel?: number;
  collapsed?: boolean; thickTop?: boolean; thickBottom?: boolean; phonetic?: boolean;
};
type ReferenceEdit = {
  previous?: { content?: { kind: string; index?: number } };
  nextSemantic?: { content?: { kind: string; index?: number } };
};

export function defaultWorksheetRow(sheetId: string, index: number) {
  return Object.freeze({
    id: `${sheetId}:row:${index}`, index, spans: Object.freeze([]), customFormat: false, hidden: false,
    customHeight: false, outlineLevel: 0, collapsed: false, thickTop: false, thickBottom: false, phonetic: false,
  });
}

export function rowHasProperties(row: GridRow) {
  return row.styleIndex !== undefined || row.height !== undefined || row.dyDescent !== undefined
    || row.customFormat || row.hidden || row.customHeight || (row.outlineLevel ?? 0) > 0
    || row.collapsed || row.thickTop || row.thickBottom || row.phonetic;
}

export function updateGridShape<Row extends GridRow>(
  worksheet: {id:string; rows:readonly Row[]; mergedRanges:readonly {reference:string}[]},
  cells: readonly Position[], plans: readonly (ReferenceEdit & {reference:Position})[],
  merges = worksheet.mergedRanges,
) {
  const touched = new Set(plans.filter(p => !p.previous || !p.nextSemantic).map(p => p.reference.row));
  if (!touched.size) return merges === worksheet.mergedRanges ? undefined :
    {rows:worksheet.rows, ...gridExtent(cells,merges)};
  const rows: (Row | ReturnType<typeof defaultWorksheetRow>)[] = worksheet.rows.filter(row => {
    if (!touched.delete(row.index) || rowHasProperties(row)) return true;
    return cells[cellOffset(cells,{row:row.index,column:1})]?.row === row.index;
  });
  for (const index of touched) {
    if (cells[cellOffset(cells,{row:index,column:1})]?.row === index) rows.push(defaultWorksheetRow(worksheet.id,index));
  }
  if (touched.size) rows.sort((left,right) => left.index-right.index);
  return { rows:Object.freeze(rows), ...gridExtent(cells,merges) };
}

// sst indices are stable until explicit compaction. Replacing a cell changes
// the number of references even if the string itself is never edited.
export function updateSharedStringReferences<T extends {referenceCount:number}>(
  items: readonly T[], plans: readonly ReferenceEdit[],
) {
  if (!items.length) return items;
  const delta = new Map<number,number>();
  for (const {previous, nextSemantic} of plans) {
    const before = previous?.content;
    const after = nextSemantic?.content;
    if (before?.kind === 'sharedString' && before.index !== undefined) delta.set(before.index, (delta.get(before.index) ?? 0) - 1);
    if (after?.kind === 'sharedString' && after.index !== undefined) delta.set(after.index, (delta.get(after.index) ?? 0) + 1);
  }
  let changed: T[] | undefined;
  for (const [index, difference] of delta) {
    if (!difference) continue;
    const item = items[index];
    if (!item || item.referenceCount + difference < 0) throw new Error('Invalid XLSX shared string reference count');
    changed ??= items.slice();
    changed[index] = Object.freeze({...item, referenceCount:item.referenceCount + difference});
  }
  return changed ? Object.freeze(changed) : items;
}
