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
import type { SlideCommand } from './slide-command.js';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { suppressSlideGestureClick } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { slideGestureReadout } from './slide-canvas-coordinates.js';
import { previewFrame } from '@mokrew/workbench/ui/pointer-gesture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type TablePen = { color: string; width: number; dash: string };
export type SlideTableTool = { kind: 'insert' } | { kind: 'erase' } | { kind: 'border'; line: TablePen };
type Axis = 'row' | 'column';
type Edge = { axis: Axis | 'diagonalDown' | 'diagonalUp'; boundary: number; segment: number; invalid: boolean; start: [number, number]; end: [number, number] };
const svgNamespace = 'http://www.w3.org/2000/svg';

function gridOffsets(tracks: Fields[], property: 'width' | 'height'): number[] {
  const sizes = tracks.map(track => numeric(track[property]));
  const total = sizes.reduce((sum, size) => sum + size, 0);
  if (!(total > 0)) return [];
  let offset = 0;
  return [0, ...sizes.map(size => (offset += size) * 100 / total)];
}

const nearest = (coordinates: number[], position: number) => coordinates.reduce((index, value, candidate) =>
  Math.abs(value - position) < Math.abs(itemAt(coordinates, index) - position) ? candidate : index, 0);
const between = (positions: number[], location: number) => {
  const index = positions.findIndex((value, index) => index > 0 && location >= Math.min(value, itemAt(positions, index - 1))
    && location <= Math.max(value, itemAt(positions, index - 1)));
  return index > 0 ? index - 1 : -1;
};

export function mountSlideTableTool(app: Workbench, node: HTMLElement, surface: HTMLElement, slide: Fields, shape: Fields,
  tool: SlideTableTool, signal: AbortSignal, exit: () => void, commit: (command: SlideCommand) => Promise<void>): () => void {
  const rows = records(shape.rows), columns = records(shape.columns);
  const grid = rows.map(row => records(row.cells));
  const rtl = shape.rightToLeft === true;
  const xs = gridOffsets(columns, 'width').map(x => rtl ? 100 - x : x);
  const ys = gridOffsets(rows, 'height');
  if (signal.aborted || !xs.length || !ys.length) return () => {};

  const lifetime = new AbortController();
  signal.addEventListener('abort', () => lifetime.abort(), { signal: lifetime.signal, once: true });
  const options = { signal: lifetime.signal };
  const layer = element('div', 'office-slide-table-tool');
  layer.dataset.tableTool = tool.kind;
  layer.setAttribute('aria-hidden', 'true');
  const vector = node.ownerDocument.createElementNS(svgNamespace, 'svg');
  vector.setAttribute('viewBox', '0 0 100 100');
  vector.setAttribute('preserveAspectRatio', 'none');
  const guide = node.ownerDocument.createElementNS(svgNamespace, 'line');
  guide.classList.add('office-slide-table-tool-guide');
  guide.setAttribute('vector-effect', 'non-scaling-stroke');
  layer.append(vector);
  node.dataset.slideTableTool = tool.kind;
  node.append(layer);
  const readout = slideGestureReadout(surface);
  const frames = previewFrame(lifetime.signal);
  let drawing = false;
  let pending = false;

  const crossesMerge = (axis: Axis, boundary: number, segment: number): boolean => {
    if (axis === 'row') return segment < 0 ? grid[boundary]?.some(cell => cell.verticalMerge === true) ?? false
      : grid[boundary]?.[segment]?.verticalMerge === true;
    return segment < 0 ? grid.some(row => row[boundary]?.horizontalMerge === true)
      : grid[segment]?.[boundary]?.horizontalMerge === true;
  };

  const candidate = (event: PointerEvent): Edge | undefined => {
    const matrix = vector.getScreenCTM();
    if (!matrix) return;
    const point = new DOMPoint(event.clientX, event.clientY);
    const local = point.matrixTransform(matrix.inverse());
    const col = nearest(xs, local.x), row = nearest(ys, local.y);
    const cellRow = between(ys, local.y);
    const cellColumn = between(xs, local.x);
    const candidates: Edge[] = [];
    if (cellRow >= 0) {
      const segment = tool.kind === 'insert' ? -1 : cellRow;
      const from = tool.kind === 'insert' ? 0 : itemAt(ys, cellRow);
      const to = tool.kind === 'insert' ? 100 : itemAt(ys, cellRow + 1);
      candidates.push({ axis: 'column', boundary: col, segment, invalid: crossesMerge('column', col, segment),
        start: [itemAt(xs, col), from], end: [itemAt(xs, col), to] });
    }
    if (cellColumn >= 0) {
      const segment = tool.kind === 'insert' ? -1 : cellColumn;
      const from = tool.kind === 'insert' ? 0 : itemAt(xs, cellColumn);
      const to = tool.kind === 'insert' ? 100 : itemAt(xs, cellColumn + 1);
      candidates.push({ axis: 'row', boundary: row, segment, invalid: crossesMerge('row', row, segment),
        start: [from, itemAt(ys, row)], end: [to, itemAt(ys, row)] });
    }
    if (tool.kind !== 'insert' && cellRow >= 0 && cellColumn >= 0) {
      let r = cellRow, c = cellColumn;
      while (r > 0 && grid[r]?.[c]?.verticalMerge) --r;
      while (c > 0 && grid[r]?.[c]?.horizontalMerge) --c;
      const owner = grid[r]?.[c];
      const x0 = (xs[c] ?? Number.NaN), x1 = (xs[c + Math.max(1, numeric(owner?.columnSpan))] ?? Number.NaN);
      const top = (ys[r] ?? Number.NaN), bottom = (ys[r + Math.max(1, numeric(owner?.rowSpan))] ?? Number.NaN);
      const left = Math.min(x0, x1), right = Math.max(x0, x1);
      if (owner && [left, right, top, bottom].every(Number.isFinite)) {
        for (const axis of ['diagonalDown', 'diagonalUp'] as const) {
          const existing = object(object(owner.borders)[axis]);
          if (tool.kind === 'erase' && (!existing.kind || existing.kind === 'none')) continue;
          candidates.push({ axis, boundary: r, segment: c, invalid: false,
            start: [left, axis === 'diagonalDown' ? top : bottom], end: [right, axis === 'diagonalDown' ? bottom : top] });
        }
      }
    }
    let best: Edge | undefined;
    let closest = 8;
    for (const edge of candidates) {
      const start = new DOMPoint(...edge.start).matrixTransform(matrix);
      const end = new DOMPoint(...edge.end).matrixTransform(matrix);
      const dx = end.x - start.x, dy = end.y - start.y;
      const squared = dx * dx + dy * dy;
      if (!squared) continue;
      const t = Math.max(0, Math.min(1, ((point.x - start.x) * dx + (point.y - start.y) * dy) / squared));
      const distance = Math.hypot(start.x + t * dx - point.x, start.y + t * dy - point.y);
      if (distance < closest) { closest = distance; best = edge }
    }
    return best;
  };

  const setLine = (line: SVGLineElement, edge: Edge) => {
    line.setAttribute('x1', String(edge.start[0]));
    line.setAttribute('y1', String(edge.start[1]));
    line.setAttribute('x2', String(edge.end[0]));
    line.setAttribute('y2', String(edge.end[1]));
  };
  const clearHover = () => {
    layer.removeAttribute('data-table-tool-edge');
    layer.removeAttribute('data-table-tool-invalid');
    guide.remove();
    readout.remove();
  };
  const show = (edge: Edge | undefined, event: PointerEvent) => {
    if (!edge) { clearHover(); return }
    layer.dataset.tableToolEdge = edge.axis + ':' + edge.boundary + (edge.segment < 0 ? '' : ':' + edge.segment);
    layer.toggleAttribute('data-table-tool-invalid', edge.invalid);
    setLine(guide, edge);
    if (!guide.isConnected) vector.append(guide);
    const index = edge.boundary + 1;
    const label = edge.invalid ? officeLabel(app, ['此边界穿过合并单元格', 'This boundary crosses a merged cell'])
      : tool.kind === 'erase' ? officeLabel(app, ['擦除这条边框', 'Erase this border'])
      : tool.kind === 'border' ? officeLabel(app, [`绘制边框 · ${tool.line.width} pt`, `Draw border · ${tool.line.width} pt`])
      : edge.axis === 'row' ? officeLabel(app, index <= rows.length ? [`在第 ${index} 行上方插入`, `Insert above row ${index}`]
        : ['在末行后插入', 'Insert after the last row'])
      : officeLabel(app, index <= columns.length ? [`在第 ${index} 列前插入`, `Insert before column ${index}`]
        : ['在末列后插入', 'Insert after the last column']);
    readout.show(label, event, edge.invalid);
  };

  const base = { slideId: stringValue(slide.id), shapeId: stringValue(shape.id) };
  const insert = (edge: Edge): SlideCommand => {
    const row = edge.axis === 'row';
    const tracks = row ? rows : columns;
    const reference = itemAt(tracks, Math.min(edge.boundary, tracks.length - 1));
    return { ...base, kind: row ? 'presentation.insertTableRow' : 'presentation.insertTableColumn',
      [row ? 'referenceRowId' : 'referenceColumnId']: reference.id,
      position: edge.boundary < tracks.length ? 'before' : 'after' };
  };
  const paint = (edges: Iterable<Edge, void, void>, line: NonNullable<SlideCommand['line']>): SlideCommand[] => {
    const commands: SlideCommand[] = [];
    for (const { axis, boundary, segment } of edges) {
      if (axis === 'diagonalDown' || axis === 'diagonalUp') {
        const owner = grid[boundary]?.[segment];
        if (owner) commands.push({ ...base, kind: 'presentation.setTableCellPaint', cellId: stringValue(owner.id),
          border: { target: axis, line } });
        continue;
      }
      const before = axis === 'row' ? grid[boundary - 1]?.[segment] : grid[segment]?.[boundary - 1];
      const after = axis === 'row' ? grid[boundary]?.[segment] : grid[segment]?.[boundary];
      const sides: [Fields | undefined, string][] = axis === 'row' ? [[before, 'bottom'], [after, 'top']]
        : [[before, rtl ? 'left' : 'right'], [after, rtl ? 'right' : 'left']];
      for (const [cell, target] of sides) if (cell && stringValue(cell.id)) {
        commands.push({ ...base, kind: 'presentation.setTableCellPaint', cellId: stringValue(cell.id),
          borderSegment: true, border: { target, line } });
      }
    }
    return commands;
  };
  const apply = (commands: SlideCommand[]) => {
    if (!commands.length) return;
    pending = true;
    app.act(async () => {
      try { await commit(commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands }) }
      finally { pending = false }
    });
  };

  layer.addEventListener('pointermove', event => {
    if (!drawing && !pending) frames.schedule(() => show(candidate(event), event));
  }, options);
  layer.addEventListener('pointerleave', () => { if (!drawing) { frames.cancel(); clearHover() } }, options);
  layer.addEventListener('pointerdown', event => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.stopPropagation();
    const first = candidate(event);
    show(first, event);
    if (!first || first.invalid || pending) return;
    frames.cancel();
    drawing = true;
    const picked = new Map<string, Edge>();
    const outlines: SVGLineElement[] = [];
    const stage = (edge: Edge | undefined) => {
      if (!edge || edge.invalid || tool.kind === 'insert') return;
      const key = edge.axis + ':' + edge.boundary + ':' + edge.segment;
      if (picked.has(key)) return;
      picked.set(key, edge);
      const line = node.ownerDocument.createElementNS(svgNamespace, 'line');
      line.classList.add('office-slide-table-border-draft');
      line.setAttribute('vector-effect', 'non-scaling-stroke');
      setLine(line, edge);
      outlines.push(line);
      vector.prepend(line);
    };
    stage(first);
    trackPointer(event, lifetime.signal, (move, frame) => {
      const edge = candidate(move);
      stage(edge);
      frame(() => show(edge, move));
    }, finish => {
      drawing = false;
      if (event.isTrusted) suppressSlideGestureClick(event.pointerId);
      const final = finish && candidate(finish);
      stage(final);
      for (const line of outlines) line.remove();
      clearHover();
      if (!finish) return;
      if (tool.kind === 'insert') {
        if (final && !final.invalid && final.axis === first.axis && final.boundary === first.boundary) apply([insert(final)]);
      } else apply(paint(picked.values(), tool.kind === 'erase' ? { kind: 'none' } : tool.line));
    }, exit);
  }, options);
  layer.addEventListener('click', event => event.stopPropagation(), options);
  lifetime.signal.addEventListener('abort', () => {
    clearHover();
    layer.remove();
    delete node.dataset.slideTableTool;
  }, { once: true });
  return () => lifetime.abort();
}
