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
import { itemAt } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import { scrollWordPaperEdge } from './word-paper-edge-scroll.js';
import { wordTableContentBounds, wordTableMetrics, wordTablePointFactor } from './word-table-selection.js';
import { measureWordTableContinuation, wordTableGeometry } from './word/render/word-table-pagination.js';

export type WordTableResizeEdge = {
  table: HTMLTableElement;
  tableId: string;
  axis: 'column' | 'row';
  line: number;
  direction: number;
  size: number;
  minimum: number;
  maximum: number;
  maxGrowth?: number;
  contentMinimum?: () => number;
  fixed?: boolean;
  column?: number;
  leading?: boolean;
  rowId?: string;
  command: (delta: number, shift: boolean) => WordCommand<'word.resizeTableColumn' | 'word.setTableRowProperties'>;
};

const edgeDistance = 4;

function columnEdge(table: HTMLTableElement, cell: HTMLTableCellElement, right: boolean,
  widths = wordTableMetrics(table)?.columns): WordTableResizeEdge | undefined {
  const tableId = table.dataset.wordTable;
  const rtl = getComputedStyle(table).direction === 'rtl';
  const after = right !== rtl;
  if (!tableId || !widths?.length || !widths.every(width => width > 0)) return;
  const leading = !after && Number(cell.dataset.wordColumn) === 0;
  const column = leading ? 0 : Number(cell.dataset.wordColumn) + (after ? cell.colSpan - 1 : -1);
  const size = widths[column];
  if (!size) return;
  const { left, right: far } = cell.getBoundingClientRect();
  const line = right ? far : left;
  const next = widths[column + 1];
  const container = wordTableContentBounds(table);
  const direction = (rtl ? -1 : 1) * (leading ? -1 : 1);
  const room = Math.max(0, (direction === 1 ? container.right - line : line - container.left) * wordTablePointFactor(table));
  const tableBox = table.getBoundingClientRect();
  const maxGrowth = Math.max(0, (rtl ? tableBox.left - container.left : container.right - tableBox.right) * wordTablePointFactor(table));
  return {
    table, tableId, axis: 'column', column, leading, line, size, direction, minimum: Math.min(12, size) - size,
    maximum: leading || next === undefined ? room : next - Math.min(12, next),
    maxGrowth: leading ? room : maxGrowth,
    command: (delta, shift) => ({ kind: 'word.resizeTableColumn', tableId, column, measuredColumns: widths, delta,
      ...(leading ? { edge: 'start' } : {}), ...(shift ? { growTable: true } : {}) }),
  };
}

function minimumRowHeight(table: HTMLTableElement, row: HTMLTableRowElement, factor: number): number {
  const parent = table.parentElement;
  if (!parent) return 0;
  const measured = wordTableGeometry(table);
  const cssScale = factor / .75;
  const geometry = { width: measured.width * cssScale, columns: measured.columns.map(column => column * cssScale) };
  const probe = element('div');
  probe.style.cssText = 'position:absolute;visibility:hidden;pointer-events:none;inset:0 auto auto 0';
  probe.inert = true;
  probe.contentEditable = 'false';
  parent.append(probe);
  try { return measureWordTableContinuation(table, row, geometry, probe, true) * factor }
  finally { probe.remove() }
}

function rowEdge(table: HTMLTableElement, row: HTMLTableRowElement, factor = wordTablePointFactor(table),
  logicalCopies = false): WordTableResizeEdge | undefined {
  const tableId = table.dataset.wordTable;
  const rowId = row.dataset.wordRow;
  if (!rowId || !tableId) return;
  const distributed = row.matches('[data-word-repeated-header],[data-word-row-fragment]');
  if (distributed && !logicalCopies) return;
  const rows = distributed ? [...table.closest<HTMLElement>('.document-body')?.querySelectorAll<HTMLTableRowElement>(
    'tr[data-word-row="' + CSS.escape(rowId) + '"]:not([data-word-repeated-header])') ?? []]
    .filter(node => node.closest('table')?.dataset.wordTable === tableId) : [row];
  if (!rows.length) return;
  const bounds = row.getBoundingClientRect();
  const measured = rows.map(node => {
    const owner = node.closest<HTMLTableElement>('table') ?? table;
    return { node, owner, factor: owner === table ? factor : wordTablePointFactor(owner) };
  });
  const size = measured.reduce((total, item) => total + item.node.getBoundingClientRect().height * item.factor, 0);
  const fixed = rows.every(node => node.dataset.wordRowHeightRule === 'exact');
  return { table, tableId, axis: 'row', rowId, line: bounds.bottom, size, direction: 1,
    minimum: Math.min(10, size) - size, maximum: Math.max(0, 1000 - size), fixed,
    contentMinimum: () => {
      const content = measured.reduce((height, item) => height + minimumRowHeight(item.owner, item.node, item.factor), 0);
      return Math.min(size, Math.max(10, Math.ceil(content * 20) / 20)) - size;
    },
    command: delta => ({ kind: 'word.setTableRowProperties', tableId, rowId,
      properties: { height: size + delta, heightRule: fixed ? 'exact' : 'at-least' } }),
  };
}

export function wordTableRulerEdges(table: HTMLTableElement): { columns: Map<number, WordTableResizeEdge>; rows: Map<number, WordTableResizeEdge> } {
  const columns = new Map<number, WordTableResizeEdge>();
  const rows = new Map<number, WordTableResizeEdge>();
  const right = getComputedStyle(table).direction !== 'rtl';
  const factor = wordTablePointFactor(table);
  const widths = wordTableMetrics(table)?.columns ?? [];
  for (const row of table.rows) {
    const edge = rowEdge(table, row, factor, true);
    if (edge) rows.set(row.rowIndex, edge);
    if (columns.size === widths.length) continue;
    for (const cell of row.cells) {
      const index = Number(cell.dataset.wordColumn) + cell.colSpan - 1;
      if (!Number.isInteger(index) || columns.has(index)) continue;
      const edge = columnEdge(table, cell, right, widths);
      if (edge) columns.set(index, edge);
    }
  }
  return { columns, rows };
}

function edgeCell(event: PointerEvent, target: Element): HTMLTableCellElement | undefined {
  const direct = target.closest<HTMLTableCellElement>(':is(td,th)[data-word-column]');
  if (direct) return direct;
  const owningTable = target.closest<HTMLTableElement>('table[data-word-table]');
  const candidates = owningTable ? [owningTable]
    : target.closest('.office-page')?.querySelectorAll<HTMLTableElement>('table[data-word-table]');
  if (!candidates) return;
  const within = (value: number, start: number, end: number) => value >= start - edgeDistance && value <= end + edgeDistance;
  for (const table of candidates) {
    const bounds = table.getBoundingClientRect();
    const { clientX: x, clientY: y } = event;
    if (!within(x, bounds.left, bounds.right) || !within(y, bounds.top, bounds.bottom)) continue;
    if (!owningTable && x > bounds.left && x < bounds.right && y > bounds.top && y < bounds.bottom) continue;
    for (const row of table.rows) {
      const r = row.getBoundingClientRect();
      if (!within(y, r.top, r.bottom)) continue;
      for (const cell of row.cells) {
        const c = cell.getBoundingClientRect();
        if (cell.hasAttribute('data-word-column') && within(x, c.left, c.right) && within(y, c.top, c.bottom)) return cell;
      }
    }
  }
  return undefined;
}

function tableEdge(event: PointerEvent): WordTableResizeEdge | undefined {
  if (!(event.target instanceof Element) || event.target.closest('button, input, select, [data-word-graphic], [data-word-picture]')) return;
  const cell = edgeCell(event, event.target);
  const table = cell?.closest<HTMLTableElement>('table[data-word-table]');
  const row = cell?.closest<HTMLTableRowElement>('tr[data-word-row]');
  if (!cell || !table || !row) return;
  const box = cell.getBoundingClientRect();
  const rowBox = row.getBoundingClientRect();
  const left = Math.abs(event.clientX - box.left), right = Math.abs(event.clientX - box.right);
  const top = Math.abs(event.clientY - rowBox.top), bottom = Math.abs(event.clientY - rowBox.bottom);
  const widthDistance = Math.min(left, right);
  const heightDistance = Math.min(top, bottom);
  if (widthDistance <= edgeDistance && widthDistance <= heightDistance) return columnEdge(table, cell, right <= left);
  if (heightDistance > edgeDistance) return;
  const source = bottom <= top ? row : table.rows.item(row.rowIndex - 1);
  return source ? rowEdge(table, source) : undefined;
}

export function wordColumnResize(root: HTMLElement, resize: (command: WordCommand<'word.resizeTableColumn' | 'word.setTableRowProperties'>) => void, label: (caption: Caption) => string, signal: AbortSignal) {
  const guide = element('div', 'word-column-guide');
  const value = element('span', 'word-table-resize-value');
  guide.append(value);
  guide.setAttribute('aria-hidden', 'true');
  const continuations: HTMLElement[] = [];
  let drag: { edge: WordTableResizeEdge; id: number; start: number; origin: number; factor: number; pointer: PointerEvent;
    fragments: HTMLTableElement[]; moved: boolean } | undefined;
  let frame = 0;
  const bounded = (edge: WordTableResizeEdge, delta: number, grow: boolean) => Math.min(
    grow ? edge.maxGrowth ?? edge.maximum : edge.maximum, Math.max(edge.minimum, delta));
  const measuredEdge = (edge: WordTableResizeEdge): WordTableResizeEdge => edge.contentMinimum
    ? { ...edge, minimum: edge.contentMinimum() } : edge;

  function finish(): void {
    const pointer = drag?.id;
    drag = undefined;
    cancelAnimationFrame(frame);
    frame = 0;
    delete root.dataset.wordTableEdge;
    guide.remove();
    for (const node of continuations.splice(0)) node.remove();
    if (pointer !== undefined && root.hasPointerCapture(pointer)) root.releasePointerCapture(pointer);
  }

  function proposal(active: NonNullable<typeof drag>, pointer: PointerEvent) {
    const { edge, start, origin, factor } = active;
    const box = edge.table.getBoundingClientRect();
    const column = edge.axis === 'column';
    const movement = (column ? pointer.clientX - box.left : pointer.clientY - box.top) - (start - origin);
    const desired = movement * edge.direction * factor;
    const delta = bounded(edge, desired, pointer.shiftKey);
    return { delta, limited: Math.abs(desired - delta) >= .1 };
  }

  function paint(): void {
    frame = 0;
    if (!drag?.moved) return;
    const { edge, origin, pointer, fragments } = drag;
    const viewport = root.getBoundingClientRect();
    if (pointer.clientX >= viewport.left - 12 && pointer.clientX <= viewport.right + 12
      && pointer.clientY >= viewport.top - 12 && pointer.clientY <= viewport.bottom + 12
      && scrollWordPaperEdge(root, pointer)) repaint();
    const { delta, limited } = proposal(drag, pointer);
    const column = edge.axis === 'column';
    const shown = fragments.flatMap(fragment => {
      const table = fragment.getBoundingClientRect();
      const left = Math.max(viewport.left, table.left), right = Math.min(viewport.right, table.right);
      const top = Math.max(viewport.top, table.top), bottom = Math.min(viewport.bottom, table.bottom);
      if (top >= bottom || left >= right) return [];
      let line: number | undefined;
      if (fragment === edge.table) line = edge.line + (column ? table.left : table.top) - origin;
      else if (column && edge.column !== undefined) {
        const rule = fragment.querySelectorAll(':scope > colgroup > col')[edge.column]?.getBoundingClientRect();
        if (rule) line = (edge.leading === (getComputedStyle(fragment).direction === 'rtl')) ? rule.right : rule.left;
      } else {
        line = [...fragment.rows].find(row => row.dataset.wordRow === edge.rowId
          && !row.hasAttribute('data-word-row-fragment'))?.getBoundingClientRect().bottom;
      }
      if (line === undefined) return [];
      line += delta * edge.direction / wordTablePointFactor(fragment);
      if (column ? line < viewport.left || line > viewport.right : line < viewport.top || line > viewport.bottom) return [];
      return [{ fragment, left, right, top, bottom, line }];
    });
    const main = shown.findIndex(item => item.fragment === edge.table);
    if (main > 0) shown.unshift(itemAt(shown.splice(main, 1), 0));
    guide.hidden = shown.length === 0;
    for (const node of continuations.splice(Math.max(0, shown.length - 1))) node.remove();
    for (const [index, entry] of shown.entries()) {
      const { fragment, left, right, top, bottom, line } = entry;
      let node = index === 0 ? guide : continuations[index - 1];
      if (!node) {
        node = element('div', 'word-column-guide word-column-guide-continuation');
        node.setAttribute('aria-hidden', 'true');
        continuations.push(node);
        root.append(node);
      }
      node.dataset.wordTableGuidePage = fragment.closest<HTMLElement>('.office-page')?.dataset.documentPage ?? '';
      node.style.left = (column ? line : left) + 'px';
      node.style.top = (column ? top : line) + 'px';
      node.style.width = (column ? 1 : right - left) + 'px';
      node.style.height = (column ? bottom - top : 1) + 'px';
    }
    guide.toggleAttribute('data-word-table-resize-limit', limited);
    value.textContent = [(edge.size + delta).toFixed(1) + ' pt', edge.fixed && label(['固定行高', 'Exact row height']),
      limited && label(['已达限值', 'At limit'])].filter(Boolean).join(' · ');
  }
  const repaint = () => { if (drag?.moved && !frame) frame = requestAnimationFrame(paint) };

  root.addEventListener('pointermove', event => {
    if (drag || event.buttons || event.pointerType === 'touch') return;
    const edge = tableEdge(event);
    if (edge) root.dataset.wordTableEdge = edge.axis;
    else delete root.dataset.wordTableEdge;
  }, { signal, capture: true });
  root.addEventListener('pointerleave', () => { if (!drag) delete root.dataset.wordTableEdge }, { signal });
  function start(event: PointerEvent, edge: WordTableResizeEdge): void {
    if (drag || event.button !== 0 || event.pointerType === 'touch' || signal.aborted) return;
    const rect = edge.table.getBoundingClientRect();
    const column = edge.axis === 'column';
    event.preventDefault();
    event.stopImmediatePropagation();
    const fragments = [...root.querySelectorAll<HTMLTableElement>('table[data-word-table="' + CSS.escape(edge.tableId) + '"]')];
    drag = { edge: measuredEdge(edge), id: event.pointerId, start: column ? event.clientX : event.clientY, origin: column ? rect.left : rect.top,
      factor: wordTablePointFactor(edge.table), pointer: event, fragments, moved: false };
    root.dataset.wordTableEdge = edge.axis;
  }
  root.addEventListener('pointerdown', event => {
    const edge = tableEdge(event);
    if (edge) start(event, edge);
  }, { signal, capture: true });
  window.addEventListener('pointermove', event => {
    if (drag?.id !== event.pointerId) return;
    const { edge, start } = drag;
    const change = (edge.axis === 'column' ? event.clientX : event.clientY) - start;
    if (!drag.moved) {
      if (Math.abs(change) < 4) return;
      drag.moved = true;
      if (root.isConnected) root.setPointerCapture(event.pointerId);
      root.append(guide);
    }
    event.preventDefault();
    event.stopPropagation();
    drag.pointer = event;
    repaint();
  }, { signal, capture: true });
  window.addEventListener('pointerup', event => {
    if (drag?.id !== event.pointerId) return;
    const { edge, moved } = drag;
    const { delta } = proposal(drag, event);
    event.preventDefault();
    event.stopPropagation();
    finish();
    if (moved && Math.abs(delta) >= .1) resize(edge.command(delta, event.shiftKey));
  }, { signal, capture: true });
  for (const type of ['lostpointercapture', 'pointercancel'] as const) {
    root.addEventListener(type, event => { if (drag?.id === event.pointerId) finish() }, { signal });
  }
  window.addEventListener('keydown', event => {
    if (!drag || event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    finish();
  }, { signal, capture: true });
  window.addEventListener('blur', finish, { signal });
  root.addEventListener('scroll', repaint, { signal });
  signal.addEventListener('abort', finish, { once: true });
  return {
    start,
    nudge: (edge: WordTableResizeEdge, change: number) => {
      if (drag || signal.aborted) return;
      edge = measuredEdge(edge);
      const delta = bounded(edge, change * edge.direction, false);
      if (Math.abs(delta) >= .1) resize(edge.command(delta, false));
    },
  };
}
