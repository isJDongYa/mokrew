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
import { optionalField } from '@mokrew/contracts/field-values';
/** Inclusive, zero-based logical columns in the owning table. */
export type Bookmark = {
  id: string; name: string; startParagraphId: string; startOffset: number;
  endParagraphId?: string; endOffset?: number; shadowedBy?: string;
  columns?: {tableId:string; first:number; last:number};
  columnIssue?: 'incomplete' | 'outside-table' | 'out-of-range' | 'empty';
};

type Block = {
  id?:string; text?:string; columnWidths?:readonly number[];
  rows?:readonly {gridBefore?:number; cells?:readonly {
    blocks:readonly Block[]; gridColumnIndex?:number; colSpan?:number;
  }[]}[];
};
type Cell = {table:{id:string; width:number}; first:number; last:number; parent?:Cell};
type Location = {id:string; index:number; length:number; cell?:Cell};
const indexes = new WeakMap<readonly Block[], {locations:Location[]; byId:Map<string,Location>}>();

// A cell with gridSpan occupies all of its logical columns. Keep the ancestors
// so a bookmark on the outer table can include text in a nested table.
export function bookmarkLocations(blocks: readonly Block[]) {
  const known = indexes.get(blocks);
  if (known) return known;
  const locations: Location[] = [];
  const byId = new Map<string,Location>();
  function visit(children:readonly Block[], parent?:Cell) {
    for (const block of children) {
      if (!block.id) continue;
      if (!block.rows) {
        if (block.text === undefined) continue;
        const entry = {id:block.id, index:locations.length, length:block.text.length, ...optionalField('cell', parent)};
        byId.set(entry.id,entry);
        locations.push(entry);
        continue;
      }
      const table = {id:block.id, width:block.columnWidths?.length ?? 0};
      for (const row of block.rows) {
        let cursor = row.gridBefore ?? 0;
        for (const cell of row.cells ?? []) {
          const first = cell.gridColumnIndex ?? cursor;
          cursor = first + (cell.colSpan ?? 1);
          table.width = Math.max(table.width,cursor);
          visit(cell.blocks,{table,first,last:cursor-1,...optionalField('parent', parent)});
        }
      }
    }
  }
  visit(blocks);
  const index = {locations,byId};
  indexes.set(blocks,index);
  return index;
}

export function bookmarkContains(blocks:readonly Block[], mark:Bookmark, id:string|undefined) {
  if (!mark.columns) return mark.columnIssue !== 'empty';
  const {tableId,first,last} = mark.columns;
  let cell = id && bookmarkLocations(blocks).byId.get(id)?.cell;
  while (cell) {
    if (cell.table.id === tableId) return cell.first <= last && cell.last >= first;
    cell = cell.parent;
  }
  return false;
}
