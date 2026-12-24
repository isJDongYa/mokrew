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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { childDrawingFrame, convertDrawingPoint, pageFrame, pointInParent } from '@mokrew/pptx-shared/drawing-frame';
import type { DrawingBounds, DrawingFrame, DrawingPoint as Point } from '@mokrew/pptx-shared/drawing-frame';
import type { Presentation, Shape, Slide } from './agentView.js';
import { area, clip, clipToRectangle, corners, envelope, lineIntersects } from './frameGeometry.js';

type Size = Presentation['slideSize'];
type Hit = {
  shapeId: string; nodeId: string; layer: number; groupPath: readonly string[]; type: string;
  bounds: DrawingBounds; polygon: Point[]; intersection: Point[];
  cellId?: string; row?: number; column?: number; textLength?: number;
};

// Coordinates refer to the page, excluding editor gutters or letterboxing.
// Pixel input describes the entire raster, not the size of the selection.
export function pptxPageRectangle(size: Size, value: unknown) {
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('请提供要反查的矩形区域。');
  const { x, y, width, height, pixelWidth, pixelHeight } = value as Record<string, number>;
  const pixels = pixelWidth !== undefined || pixelHeight !== undefined;
  if (typeof x !== 'number' || typeof y !== 'number' || !Number.isFinite(x) || !Number.isFinite(y)
    || !width || !height || width <= 0 || height <= 0 || !Number.isFinite(width) || !Number.isFinite(height)
    || pixels && (!pixelWidth || !pixelHeight || !Number.isSafeInteger(pixelWidth) || !Number.isSafeInteger(pixelHeight)
      || pixelWidth < 1 || pixelHeight < 1)) throw new TypeError('区域坐标或页面像素尺寸无效。');
  const sx = size.width / (pixelWidth ?? size.width), sy = size.height / (pixelHeight ?? size.height);
  const left = Math.max(0, x * sx), top = Math.max(0, y * sy);
  const right = Math.min(size.width, (x + width) * sx), bottom = Math.min(size.height, (y + height) * sy);
  if (right <= left || bottom <= top) throw new RangeError('反查区域与页面没有交集。');
  return { x: left, y: top, width: right - left, height: bottom - top };
}

function stops(extents: readonly (number | undefined)[], extent: number) {
  const offsets = [0];
  let total = 0;
  for (const length of extents) {
    if (!length || length <= 0 || !Number.isFinite(length)) return;
    total += length;
    offsets.push(total);
  }
  if (total > 0) return offsets.map(value => value * extent / total);
}

export function inspectPptxRegion(slide: Slide, size: Size, value: unknown, offset: number, limit: number) {
  const rect = pptxPageRectangle(size, value);
  const mask = corners(rect).map(p => ({ x: rect.x + p.x, y: rect.y + p.y }));
  const relative = (p: Point) => ({ x: p.x - rect.x, y: p.y - rect.y });
  const hits: Hit[] = [];
  let layer = 0, unresolved = 0;

  function visit(shapes: readonly Shape[], frame: DrawingFrame, groupPath: readonly string[]) {
    for (const shape of shapes) {
      if (shape.hidden || shape.opacity === 0) continue;
      layer++;
      const bounds = shape.bounds;
      if (!bounds || ![bounds.x, bounds.y, bounds.width, bounds.height, shape.rotation ?? 0].every(Number.isFinite)
        || bounds.width < 0 || bounds.height < 0) { unresolved++; continue }
      const transform = { bounds, rotation: Number(shape.rotation ?? 0), flipHorizontal: shape.flipHorizontal === true,
        flipVertical: shape.flipVertical === true };
      if (shape.children?.length) {
        const child = childDrawingFrame(frame, shape.id, transform, shape.childBounds);
        if (child.toPage) visit(shape.children, child, [...groupPath, shape.id]);
        else unresolved++;
        continue;
      }
      const hit = (local: DrawingBounds, cell?: { id: string; row: number; column: number; text?: string }) => {
        const polygon = corners(local).map(p => convertDrawingPoint(pointInParent(transform, {
          x: local.x + p.x, y: local.y + p.y,
        }), frame, pageFrame)).filter((p): p is Point => !!p);
        if (polygon.length !== 4) { unresolved++; return }
        const intersection = clipToRectangle(polygon, mask);
        if (Math.abs(area(intersection)) < 1) {
          if (Math.abs(area(polygon)) >= 1 || !lineIntersects(relative(itemAt(polygon, 0)), relative(itemAt(polygon, 2)), rect)) return;
        }
        const text = cell ? cell.text : shape.text;
        hits.push({ shapeId: shape.id, nodeId: 'pptx:shape:' + slide.id + ':' + shape.id, layer, groupPath,
          type: shape.type, polygon, bounds: envelope(polygon), intersection:intersection===polygon ? polygon.slice() : intersection,
          ...(cell ? { cellId: cell.id, row: cell.row, column: cell.column } : {}),
          ...(typeof text === 'string' ? { textLength: text.length } : {}) });
      };
      if (shape.type === 'table' && shape.columns && shape.rows) {
        const xs = stops(shape.columns.map(col => col.width), bounds.width);
        const ys = stops(shape.rows.map(row => row.height), bounds.height);
        if (xs && ys) {
          for (const row of shape.rows) for (const cell of row.cells) {
            if (cell.verticalMerge || cell.horizontalMerge) continue;
            const x = xs[cell.column], y = ys[cell.row];
            const right = xs[cell.column + (cell.columnSpan ?? 1)], bottom = ys[cell.row + (cell.rowSpan ?? 1)];
            if (x === undefined || y === undefined || right === undefined || bottom === undefined) { unresolved++; continue }
            hit({ x: shape.rightToLeft ? bounds.width - right : x, y, width: right - x, height: bottom - y }, cell);
          }
          continue;
        }
        unresolved++;
      }
      hit({ ...bounds, x: 0, y: 0 });
    }
  }
  visit(slide.elements, pageFrame, []);
  // Include lower layers even if a higher frame covers the selection.
  // Only compare hits returned in this window, against all layers above.
  hits.sort((a, b) => b.layer - a.layer);
  let tested = 0;
  const items = hits.slice(offset, offset + limit).map((hit, i) => {
    const framesAbove: { shapeId: string; cellId: string | undefined; layer: number }[] = [];
    let truncated = false;
    for (let j = 0; j < offset + i; j++) {
      if (tested++ >= 100_000 || framesAbove.length >= 16) { truncated = true; break }
      const upper = itemAt(hits, j);
      if (hit.layer === upper.layer || Math.abs(area(upper.intersection)) < 1) continue;
      const a=hit.bounds, b=upper.bounds;
      if (a.x+a.width<b.x || b.x+b.width<a.x || a.y+a.height<b.y || b.y+b.height<a.y) continue;
      if (Math.abs(area(clip(hit.intersection, upper.intersection))) >= 1) {
        framesAbove.push({ shapeId: upper.shapeId, cellId: upper.cellId, layer: upper.layer });
      }
    }
    return { ...hit, framesAbove, truncated };
  });
  return { slideId: slide.id, region: rect, units: 'EMU', basis: 'drawing-frames', unresolved,
    unchecked: ['glyph-position', 'pixel-occlusion', 'nonrectangular-masks', 'inherited-drawings'],
    hits: { total: hits.length, items, offset, ...(offset + items.length < hits.length ? { nextOffset: offset + items.length } : {}) } };
}
