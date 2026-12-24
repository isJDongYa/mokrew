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
import { cloneWordElement } from './word-dom.js';
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import { scrollWordPaperEdge } from './word-paper-edge-scroll.js';
import type { Caption } from '@mokrew/workbench/ui/values';
import { wordCell, wordCellRange, wordTableContentBounds, wordTableMetrics, wordTablePointFactor, type WordCellRange, type WordTableMetrics } from './word-table-selection.js';
import { wordTableInsertTargets } from './word-table-insert-targets.js';
import { isWordTableBandSelected, wordTableBandDrag } from './word-table-reorder.js';

function tableResizeMeasurement(table: HTMLTableElement, metrics: WordTableMetrics) {
  const parent = table.parentElement;
  if (!parent) return;
  const sample = cloneWordElement(table, HTMLTableElement, true);
  const columns = [...sample.querySelectorAll<HTMLElement>(':scope > colgroup > col')];
  const rows = new Map([...sample.rows].map(row => [row.dataset.wordRow, row]));
  const point = wordTablePointFactor(table);
  const width = metrics.columns.reduce((total, size) => total + size, 0);
  const probe = element('div');
  probe.inert = true;
  probe.contentEditable = 'false';
  probe.style.cssText = 'position:absolute;visibility:hidden;pointer-events:none;inset:0 auto auto 0';
  probe.style.inlineSize = parent.getBoundingClientRect().width * point + 'pt';
  sample.style.tableLayout = 'fixed';
  probe.append(sample);
  let previousWidth = NaN;
  let contentHeight = 0;
  return (widthScale: number, heightScale: number) => {
    sample.style.width = width * widthScale + 'pt';
    columns.forEach((col, index) => { col.style.width = itemAt(metrics.columns, index) * widthScale + 'pt' });
    parent.append(probe);
    try {
      if (widthScale !== previousWidth) {
        for (const row of rows.values()) row.style.height = '';
        contentHeight = Math.max(0, ...metrics.rows.map(({ rowId, height }) =>
          Math.ceil((rows.get(rowId)?.getBoundingClientRect().height ?? 0) * point * 20) / (20 * height)));
        previousWidth = widthScale;
      }
      heightScale = Math.max(heightScale, contentHeight);
      for (const { rowId, height } of metrics.rows) {
        const row = rows.get(rowId);
        if (row) row.style.height = height * heightScale + 'pt';
      }
      return { bounds: sample.getBoundingClientRect(), heightScale };
    }
    finally { probe.remove() }
  };
}

export function mountWordTableHandles(root: HTMLElement, signal: AbortSignal, options: {
  label: (caption: Caption) => string;
  select: (cell: HTMLTableCellElement, range: WordCellRange) => void;
  selectionFinished: () => void;
  commit: (command: WordCommand<'word.reorderTableBand' | 'word.moveTable' | 'word.resizeTable' | 'word.insertTableRow' | 'word.insertTableColumn' | 'document.batch'>) => void;
  anchorAt: (x: number, y: number) => HTMLElement | undefined;
}) {
  const handles = element('div', 'word-table-handles');
  handles.contentEditable = 'false';
  const move = button(options.label(['选择或移动表格', 'Select or move table']), event => {
    if (!event.detail && hover) { selectTable(hover); options.selectionFinished() }
  }, 'grip-vertical');
  const resize = button(options.label(['调整整表尺寸', 'Resize entire table']), () => {});
  resize.textContent = '';
  move.dataset.wordTableHandle = 'move';
  resize.dataset.wordTableHandle = 'resize';
  const rowBand = element('div', 'word-table-row-band');
  const columnBand = element('div', 'word-table-column-band');
  const preview = element('div', 'word-table-drag-preview');
  const hint = element('span', 'word-table-resize-value');
  preview.setAttribute('aria-hidden', 'true');
  const floatAnchor = icon('anchor');
  floatAnchor.classList.add('word-table-float-anchor');
  preview.append(floatAnchor, hint);
  handles.append(move, resize, rowBand, columnBand);
  root.append(handles);
  handles.hidden = true;
  let hover: HTMLTableElement | undefined;
  let motion: AbortController | undefined;

  const cellsOf = (table: HTMLTableElement) => [...table.querySelectorAll<HTMLTableCellElement>('[data-word-cell]')]
    .filter(cell => cell.closest('table') === table);
  const fragmentsOf = (table: HTMLTableElement) => [...root.querySelectorAll<HTMLTableElement>('table[data-word-table]')]
    .filter(candidate => candidate.dataset.wordTable === table.dataset.wordTable);
  const insertion = wordTableInsertTargets(root, handles, signal, { ...options, fragments: fragmentsOf });
  function selectTable(table: HTMLTableElement): void {
    const cells = fragmentsOf(table).flatMap(cellsOf);
    const first = cells[0];
    const range = wordCellRange(first, cells.at(-1), true);
    if (first && range) options.select(first, range);
  }
  function position(): void {
    if (!hover?.isConnected) { handles.hidden = true; insertion.clear(); return }
    const visible = root.getBoundingClientRect();
    const box = hover.getBoundingClientRect();
    const top = Math.max(visible.top, box.top);
    const bottom = Math.min(visible.bottom, box.bottom);
    const left = Math.max(visible.left, box.left);
    const right = Math.min(visible.right, box.right);
    handles.hidden = top >= bottom || left >= right;
    if (handles.hidden) { insertion.clear(); return }
    move.hidden = top !== box.top || left !== box.left;
    const inlineHint = options.label(['按住 Shift 拖到正文段落，将浮动表格改为行内表格', 'Shift-drag to a body paragraph to move the floating table inline']);
    if (hover.hasAttribute('data-word-floating-table')) {
      move.dataset.hint = inlineHint;
      move.setAttribute('aria-description', inlineHint);
    } else {
      move.dataset.hint = move.ariaLabel ?? '';
      move.removeAttribute('aria-description');
    }
    resize.hidden = bottom !== box.bottom || right !== box.right || hover.hasAttribute('data-word-table-fragment');
    rowBand.hidden = left !== box.left;
    columnBand.hidden = top !== box.top;
    const place = (node: HTMLElement, x: number, y: number) => {
      node.style.left = x + 'px';
      node.style.top = y + 'px';
    };
    place(move, box.left - 20, box.top - 20);
    place(resize, box.right + 2, box.bottom + 2);
    place(rowBand, box.left - 13, top);
    place(columnBand, left, box.top - 13);
    rowBand.style.height = bottom - top + 'px';
    columnBand.style.width = right - left + 'px';
    insertion.position();
  }
  function cellAt(table: HTMLTableElement, x: number, y: number): HTMLTableCellElement | undefined {
    return cellsOf(table).find(cell => {
      const box = cell.getBoundingClientRect();
      return x >= box.left && y >= box.top && x <= box.right && y <= box.bottom;
    });
  }
  root.addEventListener('pointermove', event => {
    if (motion || event.buttons || !(event.target instanceof Element) || insertion.contains(event.target)) return;
    if (handles.contains(event.target)) {
      insertion.update(hover, event.clientX, event.clientY);
      return;
    }
    const table = event.target.closest<HTMLTableElement>('table[data-word-table]');
    const bounds = hover?.getBoundingClientRect();
    if (table) hover = table;
    else if (!bounds || event.clientX < bounds.left - 22 || event.clientX > bounds.right + 18
      || event.clientY < bounds.top - 22 || event.clientY > bounds.bottom + 18) hover = undefined;
    position();
    insertion.update(hover, event.clientX, event.clientY);
  }, { signal });
  root.addEventListener('pointerleave', () => {
    if (!motion) { hover = undefined; position() }
  }, { signal });
  root.addEventListener('scroll', position, { signal });
  const observer = new ResizeObserver(position);
  observer.observe(root);

  type Band = { cell: HTMLTableCellElement; first: HTMLTableCellElement; last: HTMLTableCellElement; row?: HTMLTableRowElement; column?: number };
  function tableBand(table: HTMLTableElement, x: number, y: number, axis: 'row' | 'column'): Band | undefined {
    if (axis === 'row') {
      const row = [...table.rows].find(row => {
        const bounds = row.getBoundingClientRect();
        return y >= bounds.top && y <= bounds.bottom;
      });
      if (!row) return;
      const overlapping = cellsOf(table).filter(cell => {
        const source = cell.closest('tr');
        return source && source.rowIndex <= row.rowIndex && source.rowIndex + cell.rowSpan > row.rowIndex;
      }).sort((a, b) => Number(a.dataset.wordColumn) - Number(b.dataset.wordColumn));
      const first = overlapping[0], last = overlapping.at(-1);
      if (first && last) return { row, cell: [...row.cells].find(cell => cell.hasAttribute('data-word-cell')) ?? first, first, last };
      return;
    }
    const column = Array.from(table.querySelectorAll(':scope > colgroup > col')).findIndex(col => {
      const bounds = col.getBoundingClientRect();
      return x >= bounds.left && x <= bounds.right;
    });
    const hit = cellAt(table, x, table.getBoundingClientRect().top + 3);
    const logical = column >= 0 ? column : Number(hit?.dataset.wordColumn);
    const cells = fragmentsOf(table).flatMap(cellsOf).filter(cell => {
      const start = Number(cell.dataset.wordColumn);
      return start <= logical && logical < start + cell.colSpan;
    });
    const first = cells[0], last = cells.at(-1);
    if (first && last) return { cell: hit ?? first, first, last, column: logical };
    return undefined;
  }

  function selectBand(table: HTMLTableElement, x: number, y: number, axis: 'row' | 'column', anchor?: Band): Band | undefined {
    const target = tableBand(table, x, y, axis);
    if (!target) return;
    const original = anchor ?? target;
    const backward = target.row && original.row
      ? !!(target.row.compareDocumentPosition(original.row) & Node.DOCUMENT_POSITION_FOLLOWING)
      : (target.column ?? 0) < (original.column ?? 0);
    const range = wordCellRange(backward ? target.first : original.first, backward ? original.last : target.last, true);
    if (range) options.select(target.cell, axis === 'column' && original.column === target.column
      ? omitUndefined({ ...range, gridColumn: target.column }) : range);
    return original;
  }
  function start(event: PointerEvent): void {
    const table = hover;
    const origin = event.target instanceof Element
      ? event.target.closest<HTMLElement>('[data-word-table-handle], .word-table-row-band, .word-table-column-band') : null;
    if (!table?.dataset.wordTable || motion || event.button !== 0 || !origin) return;
    const tableId = table.dataset.wordTable;
    const axis = origin === rowBand ? 'row' : origin === columnBand ? 'column' : undefined;
    if (!axis && origin !== move && origin !== resize) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    insertion.clear();
    const geometry = table.getBoundingClientRect();
    const sheet = table.hasAttribute('data-word-floating-table') ? table.closest<HTMLElement>('.office-page') : null;
    const sheetOrigin = sheet?.getBoundingClientRect();
    // Capture the modifier when the grip is pressed. Releasing Shift must not
    // switch to a floating drop after showing an inline insertion marker.
    const toInline = !!sheet && event.shiftKey;
    const metrics = wordTableMetrics(table);
    const resizeBounds = origin === resize ? wordTableContentBounds(table) : undefined;
    const measure = origin === resize && metrics ? tableResizeMeasurement(table, metrics) : undefined;
    const minimumWidth = metrics?.columns.length ? Math.max(...metrics.columns.map(width => Math.min(1, 12 / width))) : .2;
    const minimumHeight = metrics?.rows.length ? Math.max(...metrics.rows.map(row => Math.min(1, 10 / row.height))) : 1;
    const owner = wordCell(table.parentElement);
    const section = (node: HTMLElement) => node.closest<HTMLElement>('[data-word-section]')?.dataset.wordSection;
    const gesture = motion = new AbortController();
    const bandCell = axis && cellAt(table, axis === 'row' ? geometry.left + 3 : event.clientX, axis === 'column' ? geometry.top + 3 : event.clientY);
    const bandCells = axis && fragmentsOf(table).flatMap(cellsOf);
    const reorder = axis && bandCell && bandCells && !event.shiftKey && isWordTableBandSelected(bandCells, bandCell, axis)
      ? wordTableBandDrag(root, tableId, axis, bandCell, bandCells, options.label,
        fragmentsOf(table).some(fragment => Array.from(fragment.rows).some(row =>
          row.cells.length !== metrics?.columns.length || Array.from(row.cells).some(cell => cell.colSpan !== 1 || cell.rowSpan !== 1)))) : undefined;
    const first = axis && !reorder && selectBand(table, event.clientX, event.clientY, axis);
    let bandCommand: WordCommand<'word.reorderTableBand'> | undefined;
    let target: HTMLElement | undefined;
    let targetPosition: 'before' | 'after' = 'after';
    let floatingPosition: { x: number; y: number } | undefined;
    let moved = false;
    let widthScale = 1, heightScale = 1;
    let frame = 0;
    let last: PointerEvent | undefined;
    const finish = () => {
      cancelAnimationFrame(frame);
      gesture.abort();
      motion = undefined;
      preview.remove();
      preview.removeAttribute('data-word-table-resize-limit');
      preview.removeAttribute('data-invalid');
      preview.removeAttribute('data-word-floating-table-drop');
      hint.textContent = '';
      reorder?.clear();
      target?.removeAttribute('data-word-table-drop');
      if (origin.hasPointerCapture(event.pointerId)) origin.releasePointerCapture(event.pointerId);
      position();
    };
    const draw = (autoScroll = true) => {
      frame = 0;
      if (!last || !moved) return;
      const scrolling = autoScroll && origin !== resize && scrollWordPaperEdge(root, last);
      const viewport = root.getBoundingClientRect();
      const dx = last.clientX - event.clientX, dy = last.clientY - event.clientY;
      if (axis && reorder) {
        const pointer=last;
          const fragment = fragmentsOf(table).find(candidate => {
          const bounds = candidate.getBoundingClientRect();
          return pointer.clientX >= bounds.left - (axis === 'row' ? 22 : 0) && pointer.clientX <= bounds.right
            && pointer.clientY >= bounds.top - (axis === 'column' ? 16 : 0) && pointer.clientY <= bounds.bottom;
        });
        const bounds = fragment?.getBoundingClientRect();
        const target = fragment && bounds && cellAt(fragment, axis === 'row' ? bounds.left + 3 : last.clientX,
          axis === 'column' ? bounds.top + 3 : last.clientY);
        bandCommand = reorder.update(last, fragment, target);
      } else if (axis) {
        const pointer = last;
        const fragment = axis === 'row' && fragmentsOf(table).find(candidate => {
          const box = candidate.getBoundingClientRect();
          return pointer.clientY >= box.top && pointer.clientY <= box.bottom;
        });
        selectBand(fragment || table, last.clientX, last.clientY, axis, first || undefined);
      } else if (origin === move && sheet && sheetOrigin && !toInline) {
        const bounds = sheet.getBoundingClientRect();
        const inside = last.clientX >= bounds.left && last.clientX <= bounds.right && last.clientY >= bounds.top && last.clientY <= bounds.bottom;
        const factor = wordTablePointFactor(table);
        const x = Math.max(0, Math.min(bounds.width - geometry.width, geometry.left - sheetOrigin.left + dx));
        const y = Math.max(0, Math.min(bounds.height - geometry.height, geometry.top - sheetOrigin.top + dy));
        const moved = Math.hypot(x - (geometry.left - sheetOrigin.left), y - (geometry.top - sheetOrigin.top)) * factor >= .05;
        floatingPosition = inside && moved ? { x: x * factor, y: y * factor } : undefined;
        preview.toggleAttribute('data-invalid', !inside);
        preview.toggleAttribute('data-word-floating-table-drop', inside);
        Object.assign(preview.style, { left: (inside ? bounds.left + x : geometry.left + dx) + 'px',
          top: (inside ? bounds.top + y : geometry.top + dy) + 'px', width: geometry.width + 'px', height: geometry.height + 'px' });
        hint.textContent = inside ? (x * factor).toFixed(1) + ' × ' + (y * factor).toFixed(1) + ' pt' : '';
      } else if (origin === move) {
        target?.removeAttribute('data-word-table-drop');
        const paragraph = options.anchorAt(last.clientX, last.clientY);
        target = paragraph && wordCell(paragraph) === owner && section(paragraph) === section(table) ? paragraph : undefined;
        if (target) {
          const line = target.getBoundingClientRect();
          targetPosition = !toInline && last.clientY < line.top + line.height / 2 ? 'before' : 'after';
          target.dataset.wordTableDrop = targetPosition;
        }
        hint.textContent = !toInline ? '' : target ? options.label(['移到段落后，改为行内表格', 'Move inline after paragraph'])
          : options.label(['请拖到同节的正文段落', 'Drop on a body paragraph in this section']);
        preview.toggleAttribute('data-invalid', !target);
        Object.assign(preview.style, { left: geometry.left + dx + 'px', top: geometry.top + dy + 'px',
          width: geometry.width + 'px', height: geometry.height + 'px' });
      } else {
        const requestedWidth = 1 + dx / geometry.width, requestedHeight = 1 + dy / geometry.height;
        const right = resizeBounds?.right ?? viewport.right;
        widthScale = Math.max(minimumWidth, Math.min((right - geometry.left) / geometry.width, requestedWidth));
        heightScale = Math.max(minimumHeight, requestedHeight);
        const { left, top, width, height } = table.getBoundingClientRect();
        const natural = measure?.(widthScale, heightScale);
        if (natural) heightScale = natural.heightScale;
        const visibleWidth = natural?.bounds.width ?? width * widthScale;
        const visibleHeight = natural?.bounds.height ?? height * heightScale;
        const limited = Math.abs(widthScale - requestedWidth) > .005 || Math.abs(heightScale - requestedHeight) > .005
          || visibleHeight > height * heightScale + 1;
        Object.assign(preview.style, { left: left + 'px', top: top + 'px',
          width: visibleWidth + 'px', height: visibleHeight + 'px' });
        const factor = wordTablePointFactor(table);
        preview.toggleAttribute('data-word-table-resize-limit', limited);
        hint.textContent = (visibleWidth * factor).toFixed(1) + ' × ' + (visibleHeight * factor).toFixed(1) + ' pt'
          + (limited ? ' · ' + options.label(['已达限值', 'At limit']) : '');
      }
      if (scrolling) frame = requestAnimationFrame(() => draw());
    };
    window.addEventListener('pointermove', motion => {
      if (motion.pointerId !== event.pointerId) return;
      if (!moved) {
        if (Math.hypot(motion.clientX - event.clientX, motion.clientY - event.clientY) < 4) return;
        moved = true;
        origin.setPointerCapture(event.pointerId);
        if (!axis) root.append(preview);
      }
      motion.preventDefault();
      motion.stopPropagation();
      last = motion;
      if (!frame) frame = requestAnimationFrame(() => draw());
    }, { capture: true, signal: gesture.signal });
    window.addEventListener('pointerup', up => {
      if (up.pointerId !== event.pointerId) return;
      up.stopPropagation();
      if (frame) { cancelAnimationFrame(frame); draw(false) }
      if (moved && reorder) { last = up; draw(false) }
      if (moved && origin === move && sheet) { last = up; draw(false) }
      const paragraphId = target?.dataset.paragraph;
      finish();
      if (origin === move && !moved) selectTable(table);
      if (axis && !bandCommand || origin === move && !moved) options.selectionFinished();
      if (bandCommand) options.commit(bandCommand);
      if (moved && origin === move && paragraphId) {
        selectTable(table);
        const command: WordCommand<'word.moveTable'> = { kind: 'word.moveTable', tableId, paragraphId, position: targetPosition };
        options.commit(toInline ? { kind: 'document.batch', commands: [
          { kind: 'word.positionTable', tableId, position: null }, command,
        ] } : command);
      }
      if (moved && origin === move && floatingPosition) {
        selectTable(table);
        options.commit({ kind: 'word.moveTable', tableId, floatingPosition });
      }
      if (moved && origin === resize && metrics && (Math.abs(widthScale - 1) > .001 || Math.abs(heightScale - 1) > .001)) {
        options.commit({ kind: 'word.resizeTable', tableId, measuredColumns: metrics.columns, measuredRows: metrics.rows, widthScale, heightScale });
      }
    }, { capture: true, signal: gesture.signal });
    for (const type of ['pointercancel', 'lostpointercapture'] as const) origin.addEventListener(type, finish, { signal: gesture.signal });
    window.addEventListener('blur', finish, { signal: gesture.signal });
    window.addEventListener('keydown', key => {
      if (key.key !== 'Escape' || key.isComposing) return;
      key.preventDefault();
      key.stopPropagation();
      finish();
    }, { capture: true, signal: gesture.signal });
    signal.addEventListener('abort', finish, { once: true, signal: gesture.signal });
  }
  handles.addEventListener('pointerdown', start, { signal, capture: true });
  root.addEventListener('pointerdown', event => {
    const cell = event.target instanceof Element && wordCell(event.target);
    if (hover && event.target instanceof Element && !handles.contains(event.target) && !event.target.closest('table')) {
      hover = undefined;
      position();
    }
    if (!cell || event.button !== 0 || event.pointerType === 'touch') return;
    const box = cell.getBoundingClientRect();
    const rtl = getComputedStyle(cell).direction === 'rtl';
    const offset = rtl ? box.right - event.clientX : event.clientX - box.left;
    if (offset <= 4 || offset > 10) return;
    const hit = root.ownerDocument.caretRangeFromPoint(event.clientX, event.clientY);
    if (hit?.startContainer instanceof Text && hit.startContainer.length) {
      const node = hit.startContainer;
      const at = Math.min(node.length - 1, hit.startOffset);
      hit.setStart(node, at);
      hit.setEnd(node, at + 1);
      const glyph = hit.getBoundingClientRect();
      if (event.clientX >= glyph.left && event.clientX <= glyph.right && event.clientY >= glyph.top && event.clientY <= glyph.bottom) return;
    }
    const range = wordCellRange(cell, cell, true);
    if (!range) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    options.select(cell, range);
    const selectionGesture = new AbortController();
    let capture = false;
    let frame = 0;
    let pointer: PointerEvent | undefined;
    const end = () => {
      selectionGesture.abort();
      cancelAnimationFrame(frame);
      if (cell.hasPointerCapture(event.pointerId)) cell.releasePointerCapture(event.pointerId);
    };
    const draw = (autoScroll = true) => {
      frame = 0;
      if (!pointer) return;
      const scrolling = autoScroll && scrollWordPaperEdge(root, pointer);
      const box = root.getBoundingClientRect();
      const x = Math.max(box.left, Math.min(box.left + root.clientWidth - 1, pointer.clientX));
      const y = Math.max(box.top, Math.min(box.top + root.clientHeight - 1, pointer.clientY));
      const item = wordCell(root.ownerDocument.elementFromPoint(x, y));
      const current = wordCellRange(cell, item, true);
      if (item && current) options.select(item, current);
      if (scrolling) frame = requestAnimationFrame(() => draw());
    };
    signal.addEventListener('abort', end, { once: true, signal: selectionGesture.signal });
    window.addEventListener('pointermove', move => {
      if (move.pointerId !== event.pointerId || Math.hypot(move.clientX - event.clientX, move.clientY - event.clientY) < 4) return;
      if (!capture) {
        cell.setPointerCapture(event.pointerId);
        capture = true;
      }
      move.preventDefault();
      move.stopPropagation();
      pointer = move;
      if (!frame) frame = requestAnimationFrame(() => draw());
    }, { capture: true, signal: selectionGesture.signal });
    window.addEventListener('pointerup', up => {
      if (up.pointerId !== event.pointerId) return;
      up.stopPropagation();
      if (capture) {
        cancelAnimationFrame(frame);
        pointer = up;
        draw(false);
      }
      end();
      options.selectionFinished();
    }, { capture: true, signal: selectionGesture.signal });
    window.addEventListener('pointercancel', end, { signal: selectionGesture.signal });
    cell.addEventListener('lostpointercapture', end, { signal: selectionGesture.signal });
    window.addEventListener('blur', end, { signal: selectionGesture.signal });
    window.addEventListener('keydown', key => {
      if (key.key !== 'Escape' || key.isComposing) return;
      key.preventDefault();
      key.stopPropagation();
      options.select(cell, range);
      end();
    }, { capture: true, signal: selectionGesture.signal });
  }, { signal, capture: true });
  signal.addEventListener('abort', () => { observer.disconnect(); handles.remove() }, { once: true });
}
