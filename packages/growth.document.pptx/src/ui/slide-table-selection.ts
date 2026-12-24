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
import { slideTargets, suppressSlideGestureClick } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

export function selectedSlideTable(slide: Fields, ids: readonly string[]): Fields | undefined {
  if (ids.length !== 1) return;
  const shape = slideTargets(records(slide.elements)).find(({ shape }) => shape.id === ids[0])?.shape;
  return shape?.type === 'table' ? shape : undefined;
}

export type SlideTableRange = {
  firstRow: number; lastRow: number; firstColumn: number; lastColumn: number; cells: Fields[];
};

export function slideTableRange(shape: Fields | undefined, anchor: string | undefined, end: string | undefined): SlideTableRange | undefined {
  if (shape?.type !== 'table' || !anchor || !end) return;
  const rows = records(shape.rows);
  const columns = records(shape.columns);
  const cells = rows.flatMap(row => records(row.cells)).filter(cell => !cell.horizontalMerge && !cell.verticalMerge);
  const boxes = cells.map(cell => {
    const top = numeric(cell.row), left = numeric(cell.column);
    return { cell, top, left, bottom: Math.min(rows.length - 1, top + Math.max(1, numeric(cell.rowSpan)) - 1),
      right: Math.min(columns.length - 1, left + Math.max(1, numeric(cell.columnSpan)) - 1) };
  });
  const first = boxes.find(({ cell }) => cell.id === anchor);
  const last = boxes.find(({ cell }) => cell.id === end);
  if (!first || !last) return;
  let firstRow = Math.min(first.top, last.top), lastRow = Math.max(first.bottom, last.bottom);
  let firstColumn = Math.min(first.left, last.left), lastColumn = Math.max(first.right, last.right);
  const touches = ({ top, bottom, left, right }: typeof first) =>
    bottom >= firstRow && top <= lastRow && right >= firstColumn && left <= lastColumn;
  const merged = boxes.filter(box => box.bottom > box.top || box.right > box.left);
  let changed = true;
  while (changed) {
    changed = false;
    for (const box of merged) {
      if (!touches(box)) continue;
      if (box.top >= firstRow && box.bottom <= lastRow && box.left >= firstColumn && box.right <= lastColumn) continue;
      firstRow = Math.min(firstRow, box.top);
      lastRow = Math.max(lastRow, box.bottom);
      firstColumn = Math.min(firstColumn, box.left);
      lastColumn = Math.max(lastColumn, box.right);
      changed = true;
    }
  }
  return { firstRow, lastRow, firstColumn, lastColumn, cells: boxes.filter(touches).map(({ cell }) => cell) };
}

export function paintSlideTableRange(table: Element, range: SlideTableRange | undefined, preview = false): void {
  const selected = new Set(range?.cells.map(cell => stringValue(cell.id)));
  for (const cell of table.querySelectorAll<HTMLElement>('[data-slide-cell]')) {
    const match = cell.dataset.slideCell !== undefined && selected.has(cell.dataset.slideCell);
    if (preview) cell.toggleAttribute('data-slide-cell-range-preview', match);
    else {
      cell.toggleAttribute('data-slide-cell-range', match);
      if (match) cell.setAttribute('aria-selected', 'true');
      else cell.removeAttribute('aria-selected');
    }
  }
}

export function mountSlideTableRange(table: HTMLTableElement, shape: Fields, signal: AbortSignal,
  enabled: (event: PointerEvent) => boolean, choose: (anchor: string, end: string) => void): void {
  table.dataset.slideCellSelection = '';
  table.addEventListener('pointerdown', start => {
    if (start.button !== 0 || start.ctrlKey || start.metaKey || start.shiftKey || !enabled(start)
      || !(start.target instanceof Element) || start.target.closest('button, a, [data-slide-inline-editor]')) return;
    const anchor = start.target.closest<HTMLElement>('[data-slide-cell]')?.dataset.slideCell;
    if (!anchor) return;
    const focus = ({ clientX, clientY }: PointerEvent) => {
      const target = table.ownerDocument.elementFromPoint(clientX, clientY)?.closest<HTMLElement>('[data-slide-cell]');
      return target && table.contains(target) ? target.dataset.slideCell : undefined;
    };
    let end: string | undefined;
    let moved = false;
    trackPointer(start, signal, (event, preview) => {
      if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
      moved = true;
      preview(() => {
        const candidate = focus(event);
        if (!candidate || candidate === end) return;
        end = candidate;
        paintSlideTableRange(table, end === anchor ? undefined : slideTableRange(shape, anchor, end), true);
      });
    }, finish => {
      if (!moved) return;
      if (start.isTrusted) suppressSlideGestureClick(start.pointerId);
      paintSlideTableRange(table, undefined, true);
      if (!finish) return;
      const candidate = focus(finish) ?? end;
      if (candidate && candidate !== anchor) choose(anchor, candidate);
    });
  }, { signal });
}

export function slideTableRangeCopy(range: SlideTableRange): string {
  const cells = new Map(range.cells.map(cell => [numeric(cell.row) + ':' + numeric(cell.column), stringValue(cell.text)]));
  return Array.from({ length: range.lastRow - range.firstRow + 1 }, (_, row) =>
    Array.from({ length: range.lastColumn - range.firstColumn + 1 }, (_, column) => {
      const value = cells.get((range.firstRow + row) + ':' + (range.firstColumn + column)) ?? '';
      return /["\r\n\t]/u.test(value) ? '"' + value.replaceAll('"', '""') + '"' : value;
    }).join('\t')).join('\n');
}
