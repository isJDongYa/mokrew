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
import { stringValue, itemAt, numeric, object, records } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideShapeBounds, suppressSlideGestureClick } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { slideGestureReadout, slidePointerCoordinates } from './slide-canvas-coordinates.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Bounds = ReturnType<typeof slideShapeBounds>;
type Axis = 'column' | 'row';
type Grid = { widths: number[]; heights: number[] };
const emuPerPoint = 12_700;
const minTrack = 4 * emuPerPoint;
const sum = (values: readonly number[]) => values.reduce((total, value) => total + value, 0);
const tableTracks = (shape: Fields): Grid => ({
  widths: records(shape.columns).map(column => numeric(column.width)),
  heights: records(shape.rows).map(row => numeric(row.height)),
});

function contentSize(cell: HTMLTableCellElement, axis: Axis): number {
  const content = cell.querySelector<HTMLElement>(':scope > .slide-table-cell-content');
  if (!content) return 0;
  const previous = content.style.cssText;
  if (axis === 'column') {
    content.style.insetInlineEnd = 'auto';
    content.style.inlineSize = 'min-content';
  } else {
    content.style.insetBlockEnd = 'auto';
    content.style.blockSize = 'max-content';
  }
  const size = axis === 'column' ? content.offsetWidth : content.offsetHeight;
  content.style.cssText = previous;
  return size;
}

function cellTracks(cell: HTMLTableCellElement, axis: Axis): [number, number] {
  const start = Number(axis === 'column' ? cell.dataset.slideCellColumn : cell.dataset.slideCellRow);
  return [start, start + (axis === 'column' ? cell.colSpan : cell.rowSpan)];
}

export function slideTableResizeMinimum(node: HTMLElement, shape: Fields): { width: number; height: number } {
  const bounds = slideShapeBounds(shape);
  const { widths, heights } = tableTracks(shape);
  const cells = [...node.querySelectorAll<HTMLTableCellElement>('td[data-slide-cell]')];
  const minimum = (axis: Axis, tracks: number[], length: number, pixels: number) => {
    const total = sum(tracks);
    if (!total || !pixels) return 1;
    let floor = Math.min(length, tracks.reduce((value, size) => size > 0
      ? Math.max(value, Math.min(minTrack, size) / size * total) : value, 1));
    for (const cell of cells) {
      const [start, end] = cellTracks(cell, axis);
      const span = sum(tracks.slice(start, end));
      if (span > 0) floor = Math.max(floor, contentSize(cell, axis) / pixels * length * total / span);
    }
    return Math.min(length, Math.ceil(floor));
  };
  return { width: minimum('column', widths, bounds.width, node.offsetWidth),
    height: minimum('row', heights, bounds.height, node.offsetHeight) };
}

function scaledTracks(tracks: number[], target: number): number[] {
  const total = sum(tracks);
  if (!total) return tracks;
  let offset = 0, previous = 0;
  return tracks.map((size, index) => {
    offset += size;
    const next = Math.min(target - (tracks.length - 1 - index), Math.max(previous + 1, Math.round(offset * target / total)));
    const scaled = next - previous;
    previous = next;
    return scaled;
  });
}

export function slideTableResizeCommand(slide: Fields, shape: Fields, bounds: Bounds): SlideCommand {
  const base = { slideId: stringValue(slide.id), shapeId: stringValue(shape.id) };
  const transform = { ...base, kind: 'presentation.setShapeTransform', bounds };
  const before = slideShapeBounds(shape);
  const { widths, heights } = tableTracks(shape);
  const update: SlideCommand = { ...base, kind: 'presentation.setTableTrackSizes' };
  if (bounds.width !== before.width && widths.length && bounds.width >= widths.length && sum(widths))
    update.widths = scaledTracks(widths, bounds.width);
  if (bounds.height !== before.height && heights.length && bounds.height >= heights.length && sum(heights))
    update.heights = scaledTracks(heights, bounds.height);
  return update.widths || update.heights ? { kind: 'document.batch', commands: [transform, update] } : transform;
}

export function mountSlideTableResize(app: Workbench, node: HTMLElement, table: HTMLTableElement, surface: HTMLElement,
  slide: Fields, shape: Fields, signal: AbortSignal, blocked: () => boolean,
  select: () => void, paintGrid: (tracks: Grid) => void, commit: (command: SlideCommand) => Promise<void>): void {
  const bounds = slideShapeBounds(shape);
  const locks = object(shape.locks);
  if (bounds.width <= 0 || bounds.height <= 0 || locks.noResize) return;
  const initial = tableTracks(shape);
  const { widths, heights } = initial;
  const width = sum(widths), height = sum(heights);
  if (!width || !height) return;
  const rtl = table.dir === 'rtl';
  const layer = element('div', 'office-slide-table-edges');
  const preview = element('div', 'office-slide-table-edge-preview');
  preview.setAttribute('aria-hidden', 'true');
  const points = new Intl.NumberFormat(undefined, { maximumFractionDigits: 1 });
  const bands: { element: HTMLButtonElement; axis: Axis; index: number; start: number; end: number }[] = [];
  const cells = [...table.querySelectorAll<HTMLTableCellElement>('td[data-slide-cell]')];
  const percentage = (sizes: number[], index: number) => sum(sizes.slice(0, index)) * 100 / sum(sizes);
  const x = (tracks: Grid, index: number) => rtl ? 100 - percentage(tracks.widths, index) : percentage(tracks.widths, index);
  const y = (tracks: Grid, index: number) => percentage(tracks.heights, index);
  let pending = false;

  function paintBands(tracks: Grid): void {
    for (const { element, axis, index, start, end } of bands) {
      const column = axis === 'column';
      const first = column ? y(tracks, start) : x(tracks, start);
      const last = column ? y(tracks, end) : x(tracks, end);
      element.style[column ? 'left' : 'top'] = (column ? x(tracks, index + 1) : y(tracks, index + 1)) + '%';
      element.style[column ? 'top' : 'left'] = Math.min(first, last) + '%';
      element.style[column ? 'height' : 'width'] = Math.abs(last - first) + '%';
    }
  }

  function boundary(axis: Axis, index: number, start: number, end: number): void {
    const column = axis === 'column';
    const tracks = column ? widths : heights;
    const leading = itemAt(tracks, index), following = itemAt(tracks, index + 1);
    if (leading <= 0 || following <= 0) return;
    const fixedFrame = column || Boolean(locks.noMove || locks.noChangeAspect);
    const handle = element('button', 'office-slide-table-edge');
    handle.type = 'button';
    handle.tabIndex = -1;
    handle.dataset.tableEdge = axis;
    handle.dataset.index = String(index);
    const label = officeLabel(app, column
      ? [`调整第 ${index + 1} 列宽`, `Resize column ${index + 1}`]
      : [`调整第 ${index + 1} 行高`, `Resize row ${index + 1}`]);
    handle.title = label;
    handle.setAttribute('aria-label', label);
    layer.append(handle);
    bands.push({ element: handle, axis, index, start, end });

    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0 || pending || blocked()) return;
      event.preventDefault();
      event.stopPropagation();
      select();
      const widthPx = parseFloat(getComputedStyle(node).width) || node.offsetWidth;
      const heightPx = parseFloat(getComputedStyle(node).height) || node.offsetHeight;
      const basis = slidePointerCoordinates(node, surface);
      const units = column ? width / (widthPx || 1) : height / (heightPx || 1);
      const sign = column && rtl ? -1 : 1;
      let lower = Math.min(minTrack, leading) - leading;
      let upper = fixedFrame ? following - Math.min(minTrack, following) : 2_000_000_000 - leading;
      for (const cell of cells) {
        const [first, last] = cellTracks(cell, axis);
        const includesLeading = first <= index && index < last;
        const includesFollowing = fixedFrame && first <= index + 1 && index + 1 < last;
        if (includesLeading === includesFollowing) continue;
        const occupied = sum(tracks.slice(first, last));
        const minimum = Math.min(occupied, Math.ceil(contentSize(cell, axis) * units));
        if (includesLeading) lower = Math.max(lower, minimum - occupied);
        else upper = Math.min(upper, occupied - minimum);
      }
      const style = { left: node.style.left, top: node.style.top, height: node.style.height };
      const readout = slideGestureReadout(surface);
      const draft = (move: PointerEvent) => {
        const local = new DOMPoint(move.clientX - event.clientX, move.clientY - event.clientY, 0, 0).matrixTransform(basis);
        const requested = Math.round((column ? local.x : local.y) * units * sign);
        const delta = Math.min(upper, Math.max(lower, requested));
        const changed = [...tracks];
        changed[index] = leading + delta;
        if (fixedFrame) changed[index + 1] = following - delta;
        const newBounds = { ...bounds };
        if (!fixedFrame) {
          const size = Math.max(1, Math.round(bounds.height * sum(changed) / height));
          const angle = numeric(shape.rotation) * Math.PI / 180;
          const half = (size - bounds.height) / 2;
          const flip = shape.flipVertical ? -1 : 1;
          newBounds.x += Math.round(-Math.sin(angle) * flip * half);
          newBounds.y += Math.round((Math.cos(angle) * flip - 1) * half);
          newBounds.height = size;
        }
        return { delta, changed, newBounds, limited: delta !== requested };
      };
      const paint = ({ changed, newBounds }: ReturnType<typeof draft>) => {
        const grid = column ? { widths: changed, heights } : { widths, heights: changed };
        if (!fixedFrame) {
          const ratio = parseFloat(style.height) / bounds.height;
          node.style.left = parseFloat(style.left) + (newBounds.x - bounds.x) * parseFloat(node.style.width) / bounds.width + '%';
          node.style.top = parseFloat(style.top) + (newBounds.y - bounds.y) * ratio + '%';
          node.style.height = newBounds.height * ratio + '%';
        }
        paintGrid(grid);
        paintBands(grid);
        preview.style[column ? 'left' : 'top'] = (column ? x(grid, index + 1) : y(grid, index + 1)) + '%';
        preview.dataset.tableEdge = axis;
        if (!preview.isConnected) layer.append(preview);
      };
      const restore = () => {
        Object.assign(node.style, style);
        paintGrid(initial);
        paintBands(initial);
      };
      let moved = false;
      trackPointer(event, signal, (move, frame) => {
        if (!moved && Math.hypot(move.clientX - event.clientX, move.clientY - event.clientY) < 2) return;
        moved = true;
        frame(() => {
          const next = draft(move);
          paint(next);
          const value = points.format(itemAt(next.changed, index) / emuPerPoint) + ' pt';
          const label = officeLabel(app, column
            ? [`第 ${index + 1} 列宽 ${value}`, `Column ${index + 1} width ${value}`]
            : [`第 ${index + 1} 行高 ${value}`, `Row ${index + 1} height ${value}`]);
          const limit = next.limited ? ' · ' + officeLabel(app, ['内容所需的最小尺寸', 'Minimum size for cell content']) : '';
          readout.show(label + limit, move, next.limited);
        });
      }, finish => {
        preview.remove();
        readout.remove();
        if (!moved) return;
        if (event.isTrusted) suppressSlideGestureClick(event.pointerId);
        const result = finish && draft(finish);
        if (!result?.delta) { restore(); return }
        const base = { slideId: stringValue(slide.id), shapeId: stringValue(shape.id) };
        const dimensions = { ...base, kind: 'presentation.setTableTrackSizes', [column ? 'widths' : 'heights']: result.changed };
        const mutation = fixedFrame ? dimensions : { kind: 'document.batch', commands: [
          { ...base, kind: 'presentation.setShapeTransform', bounds: result.newBounds }, dimensions,
        ] };
        pending = true;
        app.act(async () => {
          try { await commit(mutation) }
          finally {
            pending = false;
            if (!signal.aborted) restore();
          }
        });
      });
    }, { signal });
    handle.addEventListener('click', event => event.stopPropagation(), { signal });
  }

  for (const cell of cells) {
    const [row, lastRow] = cellTracks(cell, 'row');
    const [col, lastCol] = cellTracks(cell, 'column');
    if (lastCol < widths.length) boundary('column', lastCol - 1, row, lastRow);
    if (lastRow < heights.length) boundary('row', lastRow - 1, col, lastCol);
  }
  if (!bands.length) return;
  const syncTargets = () => {
    const inverse = slidePointerCoordinates(node, surface);
    if (!Number.isFinite(inverse.a)) return;
    const forward = inverse.inverse();
    const cursor = (dx: number, dy: number) => {
      const direction = (Math.round(Math.atan2(dy, dx) / (Math.PI / 4)) + 4) % 4;
      return itemAt(['col-resize', 'nwse-resize', 'row-resize', 'nesw-resize'], direction);
    };
    const columnCursor = cursor(forward.a, forward.b);
    const rowCursor = cursor(forward.c, forward.d);
    for (const { element, axis } of bands) {
      element.style.cursor = axis === 'column' ? columnCursor : rowCursor;
      const thickness = 8 * (axis === 'column' ? Math.hypot(inverse.a, inverse.c) : Math.hypot(inverse.b, inverse.d));
      element.style[axis === 'column' ? 'width' : 'height'] = thickness + 'px';
    }
  };
  paintBands(initial);
  node.append(layer);
  const observer = new ResizeObserver(syncTargets);
  observer.observe(node);
  observer.observe(surface);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
}
