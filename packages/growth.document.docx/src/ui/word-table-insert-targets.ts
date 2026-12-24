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
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

type Insertion = {
  table: HTMLTableElement;
  edge: HTMLTableRowElement | HTMLTableCellElement;
  axis: 'row' | 'column';
  rtl: boolean;
  append?: boolean;
  command: WordCommand<'word.insertTableRow' | 'word.insertTableColumn'>;
};

export function wordTableInsertTargets(root: HTMLElement, overlay: HTMLElement, signal: AbortSignal, options: {
  label: (caption: Caption) => string;
  commit: (command: WordCommand<'word.insertTableRow' | 'word.insertTableColumn'>) => void;
  fragments: (table: HTMLTableElement) => HTMLTableElement[];
}) {
  const line = element('div', 'word-table-insert-guide');
  line.setAttribute('aria-hidden', 'true');
  let current: Insertion | undefined;
  const insert = button('', () => {
    const target = current;
    clear();
    if (target && root.contains(target.table)) options.commit(target.command);
  }, 'plus', 'word-table-insert-control');
  insert.addEventListener('pointerdown', event => event.preventDefault(), { signal });
  overlay.append(line, insert);
  function clear(): void {
    current = undefined;
    insert.hidden = line.hidden = true;
  }
  function position(): void {
    if (!current?.edge.isConnected) { clear(); return }
    const { table, edge, axis, rtl } = current;
    const frame = root.getBoundingClientRect();
    const bounds = table.getBoundingClientRect();
    const boundary = edge.getBoundingClientRect();
    const row = axis === 'row';
    const x = current.append ? (bounds.left + bounds.right) / 2 - 9 : row ? (rtl ? bounds.right + 3 : bounds.left - 21) : (rtl ? boundary.left : boundary.right) - 9;
    const y = current.append ? bounds.bottom + 2 : row ? boundary.bottom - 9 : bounds.top - 21;
    if (x < frame.left || x + 18 > frame.right || y < frame.top || y + 18 > frame.bottom) { clear(); return }
    insert.hidden = false;
    line.hidden = !!current.append;
    insert.dataset.wordTableInsert = axis;
    insert.toggleAttribute('data-word-table-append',!!current.append);
    const label = options.label(current.append ? ['在表格末尾插入行','Append table row'] : row ? ['在边界插入行', 'Insert row at boundary'] : ['在边界插入列', 'Insert column at boundary']);
    insert.setAttribute('aria-label', label);
    insert.dataset.hint = label;
    Object.assign(insert.style, { left: x + 'px', top: y + 'px' });
    const left = Math.max(frame.left, bounds.left);
    const top = Math.max(frame.top, bounds.top);
    Object.assign(line.style, {
      left: (row ? left : rtl ? boundary.left : boundary.right) + 'px',
      top: (row ? boundary.bottom : top) + 'px',
      width: (row ? Math.min(frame.right, bounds.right) - left : 1) + 'px',
      height: (row ? 1 : Math.min(frame.bottom, bounds.bottom) - top) + 'px',
    });
  }
  function update(table: HTMLTableElement | undefined, x: number, y: number): void {
    const tableId = table?.dataset.wordTable;
    if (!table || !tableId) { clear(); return }
    const bounds = table.getBoundingClientRect();
    const rtl = getComputedStyle(table).direction === 'rtl';
    const offset = rtl ? x - bounds.right : bounds.left - x;
    if (offset >= 3 && offset <= 22) {
      const edge = [...table.rows].find(row => Math.abs(row.getBoundingClientRect().bottom - y) <= 5);
      const rowId = edge?.dataset.wordRow;
      if (edge && rowId && !edge.closest('[data-word-row-fragment],[data-word-repeated-header]')) {
        const crossing = [...table.rows].slice(0, edge.rowIndex + 1).some(row =>
          [...row.cells].some(cell => row.rowIndex + cell.rowSpan > edge.rowIndex + 1));
        if (!crossing) {
          current = { table, edge, axis: 'row', rtl, command: { kind: 'word.insertTableRow', tableId, referenceRowId: rowId, position: 'after' } };
          position();
          return;
        }
      }
    }
    // The bottom affordance appends to the logical table, never to an
    // intermediate page fragment or to a repeated copy of the header.
    if (x >= bounds.left && x <= bounds.right && y >= bounds.top && y <= bounds.bottom + 18 &&
        options.fragments(table).at(-1) === table) {
      const edge = table.rows[table.rows.length - 1];
      const rowId = edge?.dataset.wordRow;
      if (edge && rowId && !edge.closest('[data-word-repeated-header]')) {
        current = { table, edge, axis: 'row', rtl, append: true,
          command: { kind: 'word.insertTableRow', tableId, referenceRowId: rowId, position: 'after' } };
        position();
        return;
      }
    }
    const top = bounds.top - y;
    const first = table.rows[0];
    if (top >= 3 && top <= 22 && first) {
      const cell = [...first.cells].find(candidate => {
        const bounds = candidate.getBoundingClientRect();
        return Math.abs((rtl ? bounds.left : bounds.right) - x) <= 5;
      });
      const cellId = cell?.dataset.wordCell;
      const index = cell && Number(cell.dataset.wordColumn) + cell.colSpan;
      if (cell && cellId && index && x > bounds.left + 5 && x < bounds.right - 5) {
        const overlap = options.fragments(table).some(fragment => [...fragment.rows].some(row => [...row.cells].some(other => {
          const start = Number(other.dataset.wordColumn);
          return start < index && start + other.colSpan > index;
        })));
        if (!overlap) {
          current = { table, edge: cell, axis: 'column', rtl, command: {
            kind: 'word.insertTableColumn', tableId, referenceCellId: cellId, gridOffset: cell.colSpan,
          } };
          position();
          return;
        }
      }
    }
    clear();
  }
  clear();
  window.addEventListener('blur', clear, { signal });
  window.addEventListener('keydown', event => { if (event.key === 'Escape' && !event.isComposing) clear() }, { signal, capture: true });
  return { update, clear, position, contains: (target: Node) => insert.contains(target) };
}
