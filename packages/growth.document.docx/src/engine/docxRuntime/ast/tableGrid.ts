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
import { isList } from '@mokrew/contracts/field-values';
type Cell = { id:string; gridColumnIndex:number; colSpan?:number; verticalMerge?:string };
type Table = { id:string; columnWidths:readonly number[];
  rows:readonly {id:string; cells:readonly Cell[]; gridBefore?:number; gridAfter?:number}[] };
type Slot = {id:string; row:number; column:number; colSpan:number; masterCellId:string; rowSpan:number};
type Problem = {tableId:string; row:number; column:number; cellId:string; reason:string};
const grids = new WeakMap<Table, ReturnType<typeof buildGrid>>();

// Keep one record per physical cell, even for very wide spans. A continuation
// must cover precisely the same columns as the master in the preceding row.
function buildGrid(table:Table) {
  const slots = new Map<string,Slot>();
  const problems: Problem[] = [];
  let previous = new Map<number,Slot>();
  for (const [index,row] of table.rows.entries()) {
    let cursor = row.gridBefore ?? 0;
    const active = new Map<number,Slot>();
    for (const cell of row.cells) {
      const column = cell.gridColumnIndex + 1, colSpan = cell.colSpan ?? 1;
      const problem = (reason:string) => problems.push({tableId:table.id,row:index+1,column,cellId:cell.id,reason});
      if (slots.has(cell.id)) problem('duplicate-cell-id');
      if (column !== cursor+1 || colSpan < 1 || column+colSpan-1 > table.columnWidths.length) problem('invalid-coverage');
      cursor = column+colSpan-1;
      const slot = {id:cell.id,row:index+1,column,colSpan,masterCellId:cell.id,rowSpan:1};
      slots.set(cell.id,slot);
      if (cell.verticalMerge === 'restart') active.set(column,slot);
      if (cell.verticalMerge === 'continue') {
        const master = previous.get(column);
        if (!master || master.colSpan !== colSpan) {
          problem(master ? 'inconsistent-continuation-width' : 'orphan-continuation');
          continue;
        }
        slot.masterCellId = master.id;
        master.rowSpan++;
        active.set(column,master);
      }
    }
    previous = active;
  }
  for (const slot of slots.values()) Object.freeze(slot);
  return { slots, problems:Object.freeze(problems.map(problem=>Object.freeze(problem))) };
}

export function wordLogicalGrid(table:Table) {
  const existing = grids.get(table);
  if (existing) return existing;
  const grid = buildGrid(table);
  if (Object.isFrozen(table)) grids.set(table,grid);
  return grid;
}

export function checkWordGridEdit(table:Table, command:import('../wordTypes.js').WordDocumentEditCommand) {
  const {slots,problems} = wordLogicalGrid(table);
  const first = problems[0];
  if (first) throw Object.assign(new Error('DOCX table '+table.id+' row '+first.row+' column '+first.column+
    ' cannot be restructured: '+first.reason),{code:'docx-invalid-table-grid',...first});
  if (command.kind !== 'word.mergeTableCells' || command.cellIds === undefined) return;
  const a = slots.get(String(command.startCellId)), b = slots.get(String(command.endCellId));
  if (!a || !b || !isList(command.cellIds)) throw new Error('Invalid DOCX merge selection');
  const selected = new Set(command.cellIds);
  const left = Math.min(a.column,b.column), right = Math.max(a.column+a.colSpan,b.column+b.colSpan);
  const top = Math.min(a.row,b.row), bottom = Math.max(a.row,b.row);
  const invalid = () => Object.assign(new Error('DOCX merge selection must cover one complete rectangle'),
    {code:'docx-nonrectangular-selection',tableId:table.id});
  if (selected.size !== command.cellIds.length) throw invalid();
  for (const cell of slots.values()) {
    if (cell.row < top || cell.row > bottom || cell.column >= right || cell.column+cell.colSpan <= left) continue;
    if (cell.column < left || cell.column+cell.colSpan > right || !selected.delete(cell.id)) throw invalid();
  }
  if (selected.size) throw invalid();
}
