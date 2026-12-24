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
import { element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

type Axis = 'row' | 'column';

const bandIndex = (cell: HTMLTableCellElement, axis: Axis) => axis === 'row'
  ? cell.parentElement?.dataset.wordRow : cell.dataset.wordColumn;
const bandId = (cell: HTMLTableCellElement, axis: Axis) => axis === 'row'
  ? cell.parentElement?.dataset.wordRow : cell.dataset.wordCell;

export function isWordTableBandSelected(cells: HTMLTableCellElement[], target: HTMLTableCellElement, axis: Axis): boolean {
  const index = bandIndex(target, axis);
  const logical = cells.filter(cell => !cell.closest('[data-word-repeated-header],[data-word-row-fragment="continuation"]'));
  return index !== undefined && logical.some(cell => cell.hasAttribute('data-word-cell-selected'))
    && logical.every(cell => cell.hasAttribute('data-word-cell-selected') === (bandIndex(cell, axis) === index));
}

export function wordTableBandDrag(root: HTMLElement, tableId: string, axis: Axis, first: HTMLTableCellElement, cells: HTMLTableCellElement[],
  label: (caption: Caption) => string, restricted: boolean) {
  const guide = element('div', 'word-table-band-drop');
  guide.setAttribute('aria-hidden', 'true');
  const hint = element('span', 'word-table-resize-value');
  guide.append(hint);
  const fromId = bandId(first, axis);
  const byRow = axis === 'row';
  const fromIndex = bandIndex(first, axis);
  const order = [...new Set(cells.map(cell => bandIndex(cell, axis)))];
  const firstRowFixed = first.closest('[data-word-repeat-header],[data-word-repeated-header],[data-word-row-fragment]');
  const mac = navigator.platform.startsWith('Mac');
  return {
    update(event: PointerEvent, table?: HTMLTableElement, target?: HTMLTableCellElement): WordCommand<'word.reorderTableBand'> | undefined {
      const viewport = root.getBoundingClientRect();
      const geometricTarget = byRow ? target?.parentElement : target;
      const edge = geometricTarget?.getBoundingClientRect();
      const bounds = table?.getBoundingClientRect();
      const copy = mac ? event.altKey : event.ctrlKey;
      const targetIndex = target && order.indexOf(bandIndex(target, axis));
      const sourceIndex = order.indexOf(fromIndex);
      const toId = target && bandId(target, axis);
      const rtl = !byRow && table && getComputedStyle(table).direction === 'rtl';
      const after = edge ? byRow ? event.clientY >= edge.top + edge.height / 2
        : (event.clientX >= edge.left + edge.width / 2) !== rtl : false;
      const adjacent = !copy && targetIndex !== undefined && [sourceIndex, sourceIndex + 1].includes(targetIndex + Number(after));
      const fixed = byRow && (firstRowFixed || geometricTarget?.closest('[data-word-repeat-header],[data-word-repeated-header],[data-word-row-fragment]'));
      const available = fromId && toId && !restricted && !fixed && !adjacent && bounds && edge;
      guide.dataset.wordBandAction = available ? copy ? 'copy' : 'move' : 'blocked';
      hint.textContent = label(!available ? ['无法在此处重排', 'Cannot reorder here']
        : copy ? ['复制行列', 'Copy table band'] : ['移动行列', 'Move table band']);
      if (available) {
        const x = byRow ? Math.max(viewport.left, bounds.left) : after !== rtl ? edge.right : edge.left;
        const y = byRow ? after ? edge.bottom : edge.top : Math.max(viewport.top, bounds.top);
        Object.assign(guide.style, { left: x + 'px', top: y + 'px',
          width: (byRow ? Math.min(viewport.right, bounds.right) - x : 2) + 'px',
          height: (byRow ? 2 : Math.min(viewport.bottom, bounds.bottom) - y) + 'px' });
      } else {
        const x = Math.min(viewport.right - 142, Math.max(viewport.left, event.clientX + 10));
        const y = Math.min(viewport.bottom - 26, Math.max(viewport.top, event.clientY + 10));
        Object.assign(guide.style, { left: x + 'px', top: y + 'px', width: '0', height: '0' });
      }
      if (!guide.isConnected) root.append(guide);
      root.dataset.wordBandAction = guide.dataset.wordBandAction;
      if (available) return { kind: 'word.reorderTableBand', tableId, axis, fromId, toId, position: after ? 'after' : 'before', copy };
      return undefined;
    },
    clear() {
      guide.remove();
      delete root.dataset.wordBandAction;
    },
  };
}
