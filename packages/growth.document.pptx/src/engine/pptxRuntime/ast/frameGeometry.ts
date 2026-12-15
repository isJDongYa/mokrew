import type { DrawingBounds, DrawingPoint as Point } from '@mokrew/document/drawing/drawing-frame';

type Size = { width: number; height: number };

const cross = (a: Point, b: Point, p: Point) => (b.x - a.x) * (p.y - a.y) - (b.y - a.y) * (p.x - a.x);
export const area = (polygon: readonly Point[]) => polygon.reduce((sum, p, i) => {
  const next = polygon[(i + 1) % polygon.length]!;
  return sum + p.x * next.y - p.y * next.x;
}, 0) / 2;

// Sutherland–Hodgman on convex transformed drawing frames. A flip changes
// winding. Clipping both frames to the page excludes off-slide intersections.
export function clip(subject: Point[], mask: Point[]) {
  let result = subject;
  const winding = Math.sign(area(mask));
  if (!winding) return [];
  for (let i = 0; i < mask.length && result.length; i++) {
    const a = mask[i]!, b = mask[(i + 1) % mask.length]!;
    const input = result;
    result = [];
    let previous = input.at(-1)!;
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
export function envelope(points: Point[]): DrawingBounds {
  const xs = points.map(p => p.x), ys = points.map(p => p.y);
  const x = Math.min(...xs), y = Math.min(...ys);
  return { x, y, width: Math.max(...xs) - x, height: Math.max(...ys) - y };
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
