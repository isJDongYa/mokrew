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
type Point = { x: number; y: number };
type Command = 'M' | 'L' | 'C' | 'Z';
export type MotionSegment = { command: Command; points: Point[] };
const pointCounts = { M: 1, L: 1, C: 3, Z: 0 };

export function parseMotionPath(source: string): MotionSegment[] | undefined {
  const path = source.trim().replace(/\s*E$/iu, '');
  if (!/^[Mm]/u.test(path) || path.length > 24_000 || !/^[MLCZ\d.+\-\s]+$/iu.test(path)) return;
  const segments: MotionSegment[] = [];
  let from = { x: 0, y: 0 }, subpath = from;
  for (const [, code, coordinates] of path.matchAll(/([MLCZ])([^MLCZ]*)/giu)) {
    const command = code?.toUpperCase();
    if ((command !== 'M' && command !== 'L' && command !== 'C' && command !== 'Z') || coordinates === undefined) return;
    const numbers = coordinates.match(/[+-]?(?:\d+(?:\.\d*)?|\.\d+)/gu) ?? [];
    if (numbers.length !== pointCounts[command] * 2 || numbers.some(value => Math.abs(Number(value)) > 10)) return;
    // All three relative cubic points share the segment's original pen position.
    const points = Array.from({ length: pointCounts[command] }, (_, index) => ({
      x: Number(numbers[index * 2]) + (command === code ? 0 : from.x),
      y: Number(numbers[index * 2 + 1]) + (command === code ? 0 : from.y),
    }));
    if (command === 'M') subpath = itemAt(points, 0);
    from = points.at(-1) ?? subpath;
    segments.push({ command, points });
  }
  return segments.length > 1 ? segments : undefined;
}

export type MotionAxes = { motionOrigin?: string; motionAngle?: number };
export function motionSettings(origin: unknown, angle: unknown): MotionAxes {
  return {
    ...(typeof origin === 'string' ? { motionOrigin: origin } : {}),
    ...(typeof angle === 'number' ? { motionAngle: angle } : {}),
  };
}

// CSS translate precedes the target's own transform. Parent groups still turn
// the displacement, so a slide-layout path needs the inverse group transform.
// Use vectors (w=0) to avoid adding the translated object's position twice.
export function motionAxes(surface: HTMLElement, target: HTMLElement, effect: MotionAxes) {
  let group = new DOMMatrix();
  for (let node = target.parentElement; node && node !== surface; node = node.parentElement) {
    if (!node.classList.contains('office-slide-group')) continue;
    const transform = getComputedStyle(node).transform;
    if (transform !== 'none') group = new DOMMatrix(transform).multiply(group);
  }
  const angle = typeof effect.motionAngle === 'number' ? effect.motionAngle : 0;
  const parent = effect.motionOrigin === 'parent';
  const rotation = new DOMMatrix().rotate(angle);
  const displacement = parent ? group.multiply(rotation) : rotation;
  const local = parent ? rotation : group.inverse().multiply(rotation);
  const vector = (matrix: DOMMatrix, { x, y }: Point): Point =>
    ({ x: matrix.a * x + matrix.c * y, y: matrix.b * x + matrix.d * y });
  const width = surface.offsetWidth || 1, height = surface.offsetHeight || 1;
  const normalized = (matrix: DOMMatrix, point: Point): Point => {
    if (matrix.isIdentity) return { ...point };
    const result = vector(matrix, { x: point.x * width, y: point.y * height });
    return { x: result.x / width, y: result.y / height };
  };
  const inverse = displacement.inverse();
  return {
    toOverlay: (point: Point) => normalized(displacement, point),
    fromOverlay: (point: Point) => normalized(inverse, point),
    translate(point: Point) {
      const { x, y } = vector(local, point);
      return x + 'px ' + y + 'px';
    },
  };
}
