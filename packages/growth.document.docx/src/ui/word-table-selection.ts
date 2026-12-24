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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordDictionary } from './word-values.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import { isWordTextEditable } from './word-format-controls.js';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

export type WordCellRange = { startCellId: string; endCellId: string; gridColumn?: number; gridRowId?: string };
export type WordTableMetrics = { rows: { rowId: string; height: number }[]; columns: number[]; autoHeights?: Record<string,number> };

// Resize against the same text area used to lay out the table. An inline
// table belongs to its column, containing cell or page, even at high zoom.
export function wordTableContentBounds(table: HTMLTableElement) {
  const parent = table.parentElement;
  if (!parent) return table.getBoundingClientRect();
  const frame = parent.getBoundingClientRect();
  if (table.hasAttribute('data-word-floating-table')) return frame;
  const scale = parent.offsetWidth > 0 ? frame.width / parent.offsetWidth : 1;
  const style = getComputedStyle(parent);
  return {
    left: frame.left + (parseFloat(style.paddingLeft) + parseFloat(style.borderLeftWidth)) * scale,
    right: frame.right - (parseFloat(style.paddingRight) + parseFloat(style.borderRightWidth)) * scale,
  };
}

export function wordTablePointFactor(table: HTMLTableElement): number {
  const page = table.closest<HTMLElement>('.office-page');
  const scale = page?.offsetWidth ? page.getBoundingClientRect().width / page.offsetWidth : 1;
  return .75 / (scale || 1);
}

// The ribbon shows the automatic text height without shared border ink.
// Chromium includes half of a collapsed stroke in each adjacent row's rect.
// Keep that outer geometry for hit testing, dragging and distribution.
function wordAutoTextHeight(row:HTMLTableRowElement,pointFactor:number) {
  let tallest=0;
  for (const cell of row.cells) {
    if (cell.rowSpan!==1 || cell.colSpan!==1 || cell.dataset.wordTextDirection) return;
    const blocks=[...cell.children].filter(child=>!child.matches('[data-word-table-shared-border],[data-word-fine-stroke]'));
    const p=blocks[0];
    if (blocks.length!==1 || !p?.matches('p')) return;
    const text=getComputedStyle(p),box=getComputedStyle(cell);
    const spacing=[text.marginTop,text.marginBottom,box.paddingTop,box.paddingBottom]
      .reduce((sum,value)=>sum+Number.parseFloat(value),0);
    tallest=Math.max(tallest,p.getBoundingClientRect().height*pointFactor+spacing*.75);
  }
  return tallest;
}

export function wordTableMetrics(table: HTMLTableElement | null, forRibbon=false): WordTableMetrics | undefined {
  if (!table) return;
  const pointFactor = wordTablePointFactor(table);
  const autoHeights:Record<string,number>=wordDictionary();
  if (forRibbon && table.style.borderCollapse!=='separate') {
    for (const p of table.querySelectorAll('[data-word-east-asian-cell-line]')) {
      const row=p.closest('tr'),id=row?.dataset.wordRow;
      if (!row || !id || id in autoHeights || row.style.height || row.hasAttribute('data-word-row-fragment')
          || row.closest('table')!==table) continue;
      const height=wordAutoTextHeight(row,pointFactor);
      if (height && height>0) autoHeights[id]=height;
    }
  }
  return {
    autoHeights,
    rows: [...table.rows].flatMap(row => row.dataset.wordRow && !row.hasAttribute('data-word-row-fragment')
      ? [{ rowId: row.dataset.wordRow, height: row.getBoundingClientRect().height * pointFactor }] : []),
    columns: [...table.querySelectorAll('colgroup > col')].filter(col => col.closest('table') === table)
      .map(col => col.getBoundingClientRect().width * pointFactor),
  };
}

export function wordCell(node?: Element | null): HTMLTableCellElement | undefined {
  return node?.closest<HTMLTableCellElement>('[data-word-cell]') ?? undefined;
}

export function wordCellParagraph(cell: HTMLTableCellElement): HTMLElement | undefined {
  return [...cell.querySelectorAll<HTMLElement>('p[data-paragraph]')].find(paragraph => wordCell(paragraph) === cell);
}

export function wordTableCells(root: HTMLElement, tableId: string): HTMLTableCellElement[] {
  const cells = new Map<string, HTMLTableCellElement>();
  for (const cell of root.querySelectorAll<HTMLTableCellElement>('[data-word-cell]')) {
    const id = cell.dataset.wordCell;
    if (!id) continue;
    if (!cells.has(id) && !cell.closest('[data-word-repeated-header]')
      && cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable === tableId) cells.set(id, cell);
  }
  return [...cells.values()];
}

// Text edits change paragraph offsets without changing the selected cells.
// Drop a range whose row or either endpoint disappeared in a structural edit.
export function retainedWordCells(range: WordCellRange, table: Fields | undefined, previousTableId: string): WordCellRange | undefined {
  if (!previousTableId || table?.id !== previousTableId) return;
  const rows = records(table.rows);
  if (range.gridRowId && !rows.some(row => row.id === range.gridRowId)) return;
  const missing = new Set([range.startCellId, range.endCellId]);
  for (const row of rows) {
    for (const cell of records(row.cells)) missing.delete(stringValue(cell.id));
    if (!missing.size) return range;
  }
  return undefined;
}

function selectedCellIds(root: HTMLElement, table: Fields, range: WordCellRange) {
  const ids = new Set(wordTableCells(root, stringValue(table.id))
    .filter(cell => cell.hasAttribute('data-word-cell-selected')).flatMap(cell => cell.dataset.wordCell ?? []));
  if (!ids.has(range.startCellId) || !ids.has(range.endCellId)) return;
  return ids;
}

export function clearWordTableSelection(root: HTMLElement, table: Fields, range: WordCellRange, word: Fields) {
  const ids = selectedCellIds(root, table, range);
  if (ids) return wordCellClearPlan(word, table, ids);
  return undefined;
}

export function wordCellClearPlan(word: Fields, table: Fields, ids: ReadonlySet<string>):
  { blocked: Caption } | { command: WordCommand<'word.replaceFoundRanges'> } | undefined {
  if (word.trackChanges === true || object(object(word.settings).documentProtection).enforcement === true)
    return { blocked: ['修订或保护已开启，无法清空所选单元格。', 'Tracking or protection prevents clearing the selected cells.'] };
  const blocked: Caption = ['所选单元格包含不可编辑的内容，未清除任何文字。', 'The selection contains non-editable content. No text was cleared.'];
  // Resolve the complete range against a single AST. A stale cell or any
  // non-editable descendant aborts the whole operation before dispatch.
  const remaining = new Set(ids);
  const ranges: WordCommand<'word.replaceFoundRanges'>['ranges'] = [];
  function collect(blocks: Fields[]): boolean {
    for (const block of blocks) {
      if (block.type === 'table') {
        for (const row of records(block.rows)) for (const cell of records(row.cells)) {
          if (!collect(records(cell.blocks))) return false;
        }
        continue;
      }
      if (block.type !== 'paragraph' || !block.id || block.parentContentControlId || records(block.reviewMarkers).length) return false;
      const value = stringValue(block.text);
      if (!value) continue;
      if (!isWordTextEditable(records(block.runs))) return false;
      ranges.push({ paragraphId: stringValue(block.id), startOffset: 0, endOffset: value.length, expected: value });
    }
    return true;
  }
  for (const row of records(table.rows)) for (const cell of records(row.cells)) {
    if (remaining.delete(stringValue(cell.id)) && !collect(records(cell.blocks))) return { blocked };
  }
  if (remaining.size) return { blocked };
  if (ranges.length) return { command: { kind: 'word.replaceFoundRanges', replacement: '', ranges, keepEmptyFormat: true } };
  return undefined;
}

// Pick only visible logical cells, then read their values from the AST. The
// paper may repeat a header or split one cell across several page fragments.
// A partial selection must never authorize moving the entire table. Merged
// continuation cells are represented by the visible cell that spans them.
export function wordWholeTableSelected(root:HTMLElement,table:Fields,range:WordCellRange):boolean {
  if (range.gridColumn!==undefined || range.gridRowId!==undefined) return false;
  const selected=new Set(wordTableCells(root,stringValue(table.id))
    .filter(c=>c.hasAttribute('data-word-cell-selected')).map(c=>c.dataset.wordCell));
  return selected.has(range.startCellId) && selected.has(range.endCellId)
    && records(table.rows).every(r=>records(r.cells).every(c=>c.verticalMerge==='continue'||selected.has(stringValue(c.id))));
}

// Pick only visible logical cells, then read their values from the AST. The
// paper may repeat a header or split one cell across several page fragments.
export function wordTableClipboard(root: HTMLElement, table: Fields, range: WordCellRange, moveKey?:string) {
  const ids = selectedCellIds(root, table, range);
  if (!ids) return;
  const html = document.createElement('table');
  const lines: string[][] = [];
  let simple = true;
  const contents = (block: Fields): string => block.type === 'table'
    ? records(block.rows).map(row => records(row.cells).map(cell => records(cell.blocks).map(contents).join('\n')).join('\t')).join('\n')
    : stringValue(block.text);
  for (const row of records(table.rows)) {
    const cells = records(row.cells).filter(cell => ids.delete(stringValue(cell.id)));
    if (!cells.length) continue;
    const tr = html.insertRow();
    const values = cells.map(cell => {
      const value = records(cell.blocks).map(contents).join('\n');
      const td = tr.insertCell();
      td.textContent = value;
      if (Number(cell.colSpan)>1) td.colSpan = Number(cell.colSpan);
      if (td.colSpan>1 || cell.verticalMerge || /[\n\r\t]/u.test(value)) simple = false;
      return value;
    });
    lines.push(values);
  }
  if (ids.size || !lines.length) return;
  const width = itemAt(lines, 0).length;
  const plain = lines.map(row => row.join('\t')).join('\n');
  // Native pasteTable takes rectangular TSV. Avoid interpreting a paragraph
  // break inside a cell or a merged cell as a new row or column.
  const grid = simple && width > 1 && width <= 63 && lines.length <= 1000 && lines.length * width <= 20000
    && plain.length <= 1000000 && lines.every(row => row.length === width);
  html.dataset.mokrewWordCells = grid ? 'grid' : 'text';
  if (moveKey) html.dataset.mokrewWordMove=moveKey;
  return { plain, html: html.outerHTML };
}

export function wordAdjacentTableCell(cells: HTMLTableCellElement[], rowIds: readonly string[], active: HTMLTableCellElement,
  key: 'ArrowLeft' | 'ArrowRight' | 'ArrowUp' | 'ArrowDown'): HTMLTableCellElement | undefined {
  const rowId = (cell: HTMLTableCellElement) => cell.closest<HTMLElement>('[data-word-row]')?.dataset.wordRow ?? '';
  const row = rowId(active);
  if (key === 'ArrowLeft' || key === 'ArrowRight') {
    const neighbors = cells.filter(cell => rowId(cell) === row);
    const rtl = getComputedStyle(active.closest('table') ?? active).direction === 'rtl';
    return neighbors[neighbors.indexOf(active) + ((key === 'ArrowRight') !== rtl ? 1 : -1)];
  }
  const start = rowIds.indexOf(row);
  if (start < 0) return;
  const column = Number(active.dataset.wordColumn) || 0;
  const direction = key === 'ArrowDown' ? 1 : -1;
  const overlapping = cells.filter(cell => {
    const left = Number(cell.dataset.wordColumn) || 0;
    return cell !== active && left <= column && left + cell.colSpan > column;
  }).map(cell => ({ cell, row: rowIds.indexOf(rowId(cell)) })).filter(item => item.row >= 0);
  for (let index = start + direction; index >= 0 && index < rowIds.length; index += direction) {
    const candidate = overlapping.find(({ cell, row }) => row <= index && row + cell.rowSpan > index);
    if (candidate) return candidate.cell;
  }
  return undefined;
}

export function wordCellRange(first?: HTMLTableCellElement, last?: HTMLTableCellElement, includeSingle = false): WordCellRange | undefined {
  const tableId = first?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
  if (!first || !last || !includeSingle && first === last || !tableId || tableId !== last.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable) return;
  const startCellId = first.dataset.wordCell;
  const endCellId = last.dataset.wordCell;
  if (startCellId && endCellId) return { startCellId, endCellId };
  return undefined;
}

export function paintWordCellRange(root: HTMLElement, range?: WordCellRange): void {
  for (const cell of root.querySelectorAll('[data-word-cell-selected]')) cell.removeAttribute('data-word-cell-selected');
  if (!range) return;
  const cells = [...root.querySelectorAll<HTMLTableCellElement>('[data-word-cell]')];
  const first = cells.find(cell => cell.dataset.wordCell === range.startCellId);
  const last = cells.find(cell => cell.dataset.wordCell === range.endCellId);
  const id = first?.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable;
  if (!first || !last || !id || last.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable !== id) return;
  const tableCells = cells.filter(cell => cell.closest<HTMLElement>('[data-word-table]')?.dataset.wordTable === id);
  const rows = new Map<string, number>();
  for (const cell of tableCells) {
    const id = cell.closest<HTMLElement>('[data-word-row]')?.dataset.wordRow;
    if (id && !rows.has(id)) rows.set(id, rows.size);
  }
  const row = (cell: HTMLTableCellElement) => rows.get(cell.closest<HTMLElement>('[data-word-row]')?.dataset.wordRow ?? '') ?? 0;
  const column = (cell: HTMLTableCellElement) => Number(cell.dataset.wordColumn) || 0;
  // An explicit row selection includes the cells that start in that row.
  // A vertical merge belongs to its first row and does not add the other
  // cells from the continuation rows to the selection.
  if (range.gridRowId !== undefined) {
    for (const cell of tableCells) {
      if (cell.closest<HTMLElement>('[data-word-row]')?.dataset.wordRow === range.gridRowId)
        cell.dataset.wordCellSelected = '';
    }
    return;
  }
  // The explicit column command highlights a spanning cell once. Only a
  // rectangular drag should expand the other rows to match that cell's span.
  if (range.gridColumn !== undefined) {
    for (const cell of tableCells) {
      if (column(cell) <= range.gridColumn && range.gridColumn < column(cell) + cell.colSpan)
        cell.dataset.wordCellSelected = '';
    }
    return;
  }
  let top = Math.min(row(first), row(last)), bottom = Math.max(row(first) + first.rowSpan, row(last) + last.rowSpan);
  let left = Math.min(column(first), column(last)), right = Math.max(column(first) + first.colSpan, column(last) + last.colSpan);
  const intersects = (cell: HTMLTableCellElement) => row(cell) < bottom && row(cell) + cell.rowSpan > top
    && column(cell) < right && column(cell) + cell.colSpan > left;
  let expanded: boolean;
  do {
    expanded = false;
    for (const cell of tableCells) {
      if (!intersects(cell)) continue;
      const y = row(cell), x = column(cell);
      if (y >= top && y + cell.rowSpan <= bottom && x >= left && x + cell.colSpan <= right) continue;
      top = Math.min(top, y);
      bottom = Math.max(bottom, y + cell.rowSpan);
      left = Math.min(left, x);
      right = Math.max(right, x + cell.colSpan);
      expanded = true;
    }
  } while (expanded);
  for (const cell of tableCells) if (intersects(cell)) cell.dataset.wordCellSelected = '';
}
