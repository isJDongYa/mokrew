import { formatXlsxCellReference, parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';

// Grid rows and cells are ordered and unique (enforced by worksheetGridXml).
type Position = { row: number; column: number };
export function cellOffset(cells: readonly Position[], target: Position): number {
  let left = 0, right = cells.length;
  while (left < right) {
    const middle = (left + right) >>> 1;
    const cell = cells[middle]!;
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
    if (rows[middle]!.index < target) left = middle + 1;
    else right = middle;
  }
  return left;
}

import { isGridVector } from './rowPages.js';

type Cell = Position & {formula?: {kind:string}};
const specialCells = new WeakMap<readonly Cell[],readonly Cell[]>();
export function groupedFormulas<T extends Cell>(cells: readonly T[]): readonly T[] {
  if (isGridVector(cells)) return [];
  let group = specialCells.get(cells);
  if (!group) {
    group = cells.filter(cell => cell.formula && cell.formula.kind !== 'normal');
    if (Object.isFrozen(cells)) specialCells.set(cells,group);
  }
  return group as readonly T[];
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
