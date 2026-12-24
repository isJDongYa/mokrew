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
import { cloneWordElement } from '../../word-dom.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { planWordParagraphSplit } from './word-paragraph-flow.js';
import { layoutWordTabs } from './word-tabs.js';

export type WordTableGeometry = { width: number; columns: number[] };

export function wordTableGeometry(table: HTMLTableElement): WordTableGeometry {
  const columns = [...table.querySelectorAll(':scope > colgroup > col')].map(col => col.getBoundingClientRect().width);
  return { width: table.getBoundingClientRect().width, columns };
}

export function wordTableStartHeight(rows: HTMLTableRowElement[], heights: number[]): number {
  const firstData = rows.findIndex(row => !row.hasAttribute('data-word-repeat-header'));
  if (firstData < 0) return heights.reduce((sum, height) => sum + height, 0);
  const row = itemAt(rows, firstData);
  const prefix = heights.slice(0, firstData).reduce((sum, height) => sum + height, 0);
  if (row.dataset.wordCanSplit === 'false' || [...row.cells].some(cell => cell.rowSpan > 1)) return prefix + (heights[firstData] ?? 0);
  const start = Math.max(0, ...[...row.cells].map(cell => {
    const first = cell.firstElementChild;
    if (!first) return 0;
    const style = getComputedStyle(first);
    const actual = first.getBoundingClientRect().height;
    const line = parseFloat(style.lineHeight) || parseFloat(style.fontSize) * 1.35 || 16;
    const content = first instanceof HTMLElement && first.tagName === 'P' && !first.hasAttribute('data-word-keep-lines')
      ? Math.min(actual, line * (first.dataset.wordWidowControl === 'false' ? 1 : 2)) : actual;
    const box = getComputedStyle(cell);
    const space = (parseFloat(box.paddingTop) || 0) + (parseFloat(box.paddingBottom) || 0)
      + (parseFloat(style.marginTop) || 0) + (parseFloat(style.marginBottom) || 0);
    return content + space;
  }));
  return prefix + Math.min(heights[firstData] ?? start, start);
}

export function wordTableFragment(table: HTMLTableElement, geometry?: WordTableGeometry): HTMLTableElement {
  const fragment = cloneWordElement(table, HTMLTableElement);
  const group = table.querySelector(':scope > colgroup');
  const columns = group ? cloneWordElement(group, HTMLElement, true) : undefined;
  if (columns) fragment.append(columns);
  if (geometry?.columns.length && geometry.width > 0) {
    fragment.style.width = geometry.width + 'px';
    fragment.style.tableLayout = 'fixed';
    for (const [index, column] of [...(columns?.children ?? [])].entries()) {
      const width = geometry.columns[index];
      if (width && column instanceof HTMLElement) column.style.width = width + 'px';
    }
  }
  return fragment;
}

// Native rowSpan cannot cross two table elements. Relax it only after a merged
// group has failed to fit a fresh page. The text, links and note anchors stay
// on the master. Empty continuations point at that same logical cell.
export function expandWordTableMerges(rows: HTMLTableRowElement[], headerRows: number): boolean {
  let expanded = false;
  for (const [index, row] of rows.entries()) for (const cell of [...row.cells]) {
    const span = cell.rowSpan;
    if (span < 2 || index + span <= headerRows || index + span > rows.length) continue;
    expanded = true;
    cell.rowSpan = 1;
    const column = Number(cell.dataset.wordColumn);
    const parts = [cell];
    for (let offset = 1; offset < span; offset++) {
      const target = itemAt(rows, index + offset);
      const continuation = cloneWordElement(cell, HTMLTableCellElement);
      continuation.dataset.wordMergeContinuation = '';
      // Retain gridBefore and gridAfter placeholders around the real cells.
      const after = [...target.cells].find(other => Number(other.dataset.wordColumn) > column)
        ?? (target.cells.length && itemAt(target.cells, target.cells.length - 1).hasAttribute('data-word-grid-gap')
          && (target.cells.length > 1 || column === 0) ? target.lastElementChild : null);
      target.insertBefore(continuation, after);
      parts.push(continuation);
    }
    const edges = cell.dataset.wordGridEdges?.split(' ');
    for (const [offset, part] of parts.entries()) {
      if (offset) {
        part.style.borderTop = '0';
        part.style.paddingTop = '0';
      }
      if (offset < span - 1) {
        part.style.borderBottom = '0';
        part.style.paddingBottom = '0';
      }
      if (edges) part.dataset.wordGridEdges = edges.filter(side =>
        (side !== 'top' || offset === 0) && (side !== 'bottom' || offset === span - 1)).join(' ');
    }
    // Nonuniform vertical borders are painted as percentages of the merged
    // cell height. Clip each segment to its own track before fragmenting.
    const heights = rows.slice(index, index + span).map(track => parseFloat(track.style.height) || 1);
    const height = heights.reduce((a, b) => a + b, 0);
    for (const edge of cell.querySelectorAll<HTMLElement>(':scope > [data-word-table-shared-border]')) {
      const side = edge.dataset.wordTableSharedBorder;
      if (side === 'top') continue;
      if (side === 'bottom') {
        itemAt(parts, span - 1).append(edge);
        continue;
      }
      const start = parseFloat(edge.style.top) * height / 100;
      const end = start + parseFloat(edge.style.height) * height / 100;
      let top = 0;
      for (const [offset, size] of heights.entries()) {
        const from = Math.max(start, top);
        const to = Math.min(end, top + size);
        if (to > from + .001) {
          const segment = cloneWordElement(edge, HTMLElement);
          segment.style.top = (from - top) / size * 100 + '%';
          segment.style.height = (to - from) / size * 100 + '%';
          itemAt(parts, offset).append(segment);
        }
        top += size;
      }
      edge.remove();
    }
  }
  return expanded;
}

type SplitParagraph = NonNullable<ReturnType<typeof planWordParagraphSplit>>;

export function planWordTableRowSplit(table: HTMLTableElement, row: HTMLTableRowElement, geometry: WordTableGeometry,
  probe: HTMLElement, room: number) {
  if (room < 12 || [...row.cells].some(cell => cell.rowSpan > 1 || cell.querySelector(':scope > .word-vertical-cell'))) return;
  const measurement = wordTableFragment(table, geometry);
  const sampled = cloneWordElement(row, HTMLTableRowElement, true);
  sampled.style.height = '';
  for (const cell of sampled.cells) cell.style.verticalAlign = 'top';
  measurement.append(sampled);
  probe.append(measurement);
  try {
    layoutWordTabs(measurement);
    const top = sampled.getBoundingClientRect().top;
    const pieces = [...row.cells].map((cell, index) => {
      const test = itemAt(sampled.cells, index);
      const metrics = getComputedStyle(test);
      const measure = (name: string) => parseFloat(metrics.getPropertyValue(name)) || 0;
      const stop = top + room - measure('padding-bottom') - measure('border-bottom-width');
      const width = test.getBoundingClientRect().width - measure('padding-left') - measure('padding-right')
        - measure('border-left-width') - measure('border-right-width');
      const children = [...cell.children].filter((node): node is HTMLElement => node instanceof HTMLElement);
      const parts: HTMLElement[] = [];
      let cut: SplitParagraph | undefined;
      for (const [position, child] of children.entries()) {
        const display = itemAt(test.children, position);
        const box = display.getBoundingClientRect();
        const margin = parseFloat(getComputedStyle(display).marginBottom) || 0;
        if (child.hasAttribute('data-word-table-shared-border')) continue;
        if (box.bottom + margin <= stop + .05) {
          parts.push(child);
          continue;
        }
        if (child.tagName === 'P' && width > 0 && stop - box.top > 10 && !child.hasAttribute('data-word-keep-lines')) {
          const next = child.nextSibling;
          cut = planWordParagraphSplit(child, probe, width, stop - box.top, child.dataset.wordWidowControl === 'false' ? 1 : 2, parts.length > 0);
          cell.insertBefore(child, next);
        }
        break;
      }
      return { parts, cut, count: children.filter(child => !child.hasAttribute('data-word-table-shared-border')).length };
    });
    if (!pieces.some(({ parts, cut }) => parts.length > 0 || cut)
        || pieces.every(({ parts, cut, count }) => parts.length === count && !cut)) return;
    for (const [index, cell] of [...sampled.cells].entries()) {
      const { parts, cut } = itemAt(pieces, index);
      cell.replaceChildren(...parts.map(part => part.cloneNode(true)), ...(cut ? [cut.preview.cloneNode(true)] : []));
    }
    const height = sampled.getBoundingClientRect().height;
    if (height <= 0 || height > room + .5) return;
    return {
      preview: sampled,
      height,
      take() {
        const head = cloneWordElement(row, HTMLTableRowElement);
        head.style.height = row.style.height = '';
        head.dataset.wordRowFragment = row.dataset.wordRowFragment ? 'continuation' : 'start';
        row.dataset.wordRowFragment = 'continuation';
        for (const [index, cell] of [...row.cells].entries()) {
          const { parts, cut } = itemAt(pieces, index);
          const leading = cloneWordElement(cell, HTMLTableCellElement);
          leading.style.verticalAlign = cell.style.verticalAlign = 'top';
          leading.append(...parts, ...(cut ? [cut.take()] : []));
          for (const edge of cell.querySelectorAll<HTMLElement>(':scope > [data-word-table-shared-border]')) {
            if (edge.dataset.wordTableSharedBorder === 'top') leading.append(edge);
            else if (edge.dataset.wordTableSharedBorder !== 'bottom') leading.append(cloneWordElement(edge, HTMLElement));
          }
          head.append(leading);
        }
        return head;
      },
    };
  } finally { measurement.remove() }
}

export function measureWordTableContinuation(table: HTMLTableElement, row: HTMLTableRowElement, geometry: WordTableGeometry, probe: HTMLElement,
  naturalHeight = false): number {
  const measurement = wordTableFragment(table, geometry);
  const replica = cloneWordElement(row, HTMLTableRowElement, true);
  if (naturalHeight) replica.style.height = '';
  measurement.append(replica);
  probe.append(measurement);
  try {
    layoutWordTabs(measurement);
    return replica.getBoundingClientRect().height;
  } finally { measurement.remove() }
}
