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
import { itemAt } from '@mokrew/contracts/field-values';
import type { DrawingBounds, DrawingPoint as Point } from '@mokrew/pptx-shared/drawing-frame';

type Size = { width: number; height: number };

const cross = (a: Point, b: Point, p: Point) => (b.x - a.x) * (p.y - a.y) - (b.y - a.y) * (p.x - a.x);
export const area = (polygon: readonly Point[]) => polygon.reduce((sum, p, i) => {
  const next = itemAt(polygon, (i + 1) % polygon.length);
  return sum + p.x * next.y - p.y * next.x;
}, 0) / 2;

// Sutherland–Hodgman on convex transformed drawing frames. A flip changes
// winding. Clipping both frames to the page excludes off-slide intersections.
export function clip(subject: Point[], mask: Point[]) {
  let result = subject;
  const winding = Math.sign(area(mask));
  if (!winding) return [];
  for (let i = 0; i < mask.length && result.length; i++) {
    const a = itemAt(mask, i), b = itemAt(mask, (i + 1) % mask.length);
    const input = result;
    result = [];
    let previous = itemAt(input, input.length - 1);
    let distance = winding * cross(a, b, previous);
    for (const point of input) {
      const next = winding * cross(a, b, point);
      if ((distance < 0) !== (next < 0)) {
        const t = distance / (distance - next);
        result.push({ x: previous.x + t * (point.x - previous.x), y: previous.y + t * (point.y - previous.y) });
      }
      if (next >= 0) result.push(point);
      previous = point;
      distance = next;
    }
  }
  return result;
}

export const corners = ({ width, height }: Size) => [{ x: 0, y: 0 }, { x: width, y: 0 }, { x: width, y: height }, { x: 0, y: height }];
// Broad phase for a positive, axis-aligned viewport only. Keep touching
// edges for zero-area connectors, and preserve the original point order.
export function clipToRectangle(points: Point[], mask: Point[]) {
  if (!(area(mask)>0)) return clip(points,mask);
  const topLeft=itemAt(mask, 0), bottomRight=itemAt(mask, 2);
  let left=0, right=0, above=0, below=0;
  for (const p of points) {
    if (p.x < topLeft.x) left++;
    else if (p.x > bottomRight.x) right++;
    if (p.y < topLeft.y) above++;
    else if (p.y > bottomRight.y) below++;
  }
  if (!left && !right && !above && !below) return points;
  if (left===points.length || right===points.length || above===points.length || below===points.length) return [];
  return clip(points,mask);
}
export function envelope(points: Point[]): DrawingBounds {
  let x=Infinity, y=Infinity, right=-Infinity, bottom=-Infinity;
  for (const point of points) {
    x=Math.min(x,point.x); y=Math.min(y,point.y);
    right=Math.max(right,point.x); bottom=Math.max(bottom,point.y);
  }
  return { x, y, width: right - x, height: bottom - y };
}
export function lineIntersects(a: Point, b: Point, size: Size) {
  let low = 0, high = 1;
  for (const [start, delta, limit] of [[a.x, b.x - a.x, size.width], [a.y, b.y - a.y, size.height]] as const) {
    if (!delta) { if (start < 0 || start > limit) return false; continue }
    const from = -start / delta, to = (limit - start) / delta;
    low = Math.max(low, Math.min(from, to));
    high = Math.min(high, Math.max(from, to));
  }
  return low <= high;
}
