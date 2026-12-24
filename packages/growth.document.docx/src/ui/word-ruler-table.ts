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
import { button } from '@mokrew/workbench/ui/elements';
import { wordTableRulerEdges } from './word-column-resize.js';
import type { wordColumnResize, WordTableResizeEdge } from './word-column-resize.js';

export type WordRulerTable = {
  current: () => HTMLTableElement | undefined;
  resize: ReturnType<typeof wordColumnResize>;
  columnLabel: string;
  rowLabel: string;
};

export function wordRulerTable(horizontal: HTMLElement, vertical: HTMLElement, viewport: HTMLElement,
  options: WordRulerTable, signal: AbortSignal): () => void {
  type Marker = { control: HTMLButtonElement; edge: WordTableResizeEdge };
  const markers = new Map<string, Marker>();
  function add(index: number, edge: WordTableResizeEdge, track: HTMLElement, label: string): Marker {
    const control = button(label + ' ' + (index + 1), () => {}, undefined, 'word-ruler-table-edge');
    control.textContent = '';
    control.dataset.wordRulerTableEdge = edge.axis;
    control.dataset.wordRulerTableIndex = String(index);
    control.setAttribute('role', 'slider');
    control.setAttribute('aria-orientation', edge.axis === 'column' ? 'horizontal' : 'vertical');
    const result = { control, edge };
    control.addEventListener('pointerdown', event => options.resize.start(event, result.edge), { signal });
    control.addEventListener('keydown', event => {
      const column = result.edge.axis === 'column';
      const keys = column ? ['ArrowLeft', 'ArrowRight'] : ['ArrowUp', 'ArrowDown'];
      const step = keys.indexOf(event.key);
      if (event.isComposing || step < 0) return;
      event.preventDefault();
      options.resize.nudge(result.edge, (step === 0 ? -1 : 1) * (event.shiftKey ? 6 : 1));
    }, { signal });
    track.append(control);
    return result;
  }
  return () => {
    const table = options.current();
    const active = new Set<string>();
    if (table) {
      const within = viewport.getBoundingClientRect();
      const { columns, rows } = wordTableRulerEdges(table);
      for (const [track, edges, label] of [[horizontal, columns, options.columnLabel], [vertical, rows, options.rowLabel]] as const) {
        const origin = track.getBoundingClientRect();
        const column = track === horizontal;
        for (const [index, edge] of edges) {
          const key = edge.tableId + '/' + edge.axis + '/' + index;
          const visible = column ? edge.line >= within.left && edge.line <= within.right : edge.line >= within.top && edge.line <= within.bottom;
          if (!visible) continue;
          active.add(key);
          const marker = markers.get(key) ?? add(index, edge, track, label);
          markers.set(key, marker);
          marker.edge = edge;
          marker.control.style[column ? 'left' : 'top'] = edge.line - (column ? origin.left : origin.top) + 'px';
          marker.control.setAttribute('aria-valuenow', String(Math.round(edge.size * 10) / 10));
          marker.control.setAttribute('aria-valuemin', String(Math.round((edge.size + edge.minimum) * 10) / 10));
          marker.control.setAttribute('aria-valuemax', String(Math.round((edge.size + edge.maximum) * 10) / 10));
          marker.control.setAttribute('aria-valuetext', edge.size.toFixed(1) + ' pt');
        }
      }
    }
    for (const [key, marker] of markers) if (!active.has(key)) {
      marker.control.remove();
      markers.delete(key);
    }
  };
}
