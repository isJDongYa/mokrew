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
type Point = { readonly x: number; readonly y: number };

export function isStraightDrawingLinePreset(preset: unknown): boolean {
  return preset === 'line' || preset === 'lineInv' || preset === 'straightConnector1';
}

export function isDrawingLinePreset(preset: unknown): boolean {
  return isStraightDrawingLinePreset(preset) || typeof preset === 'string' && /^(?:bent|curved)Connector[2-5]$/u.test(preset);
}

export function fitDrawingLine(start: Point, end: Point, inverted = false, minimumExtent: 0 | 1 = 1) {
  const width = Math.max(minimumExtent, Math.round(Math.abs(end.x - start.x)));
  const height = Math.max(minimumExtent, Math.round(Math.abs(end.y - start.y)));
  return {
    bounds: {
      x: Math.round(Math.min(start.x, end.x)), y: Math.round(Math.min(start.y, end.y)),
      width, height,
    },
    rotation: 0,
    flipHorizontal: width > 0 && start.x > end.x,
    flipVertical: height > 0 && (inverted ? start.y < end.y : start.y > end.y),
  };
}

export function snapDrawingLineEndpoint(anchor: Point, end: Point): Point {
  const x = end.x - anchor.x, y = end.y - anchor.y;
  const step = Math.PI / 12;
  const angle = Math.round(Math.atan2(y, x) / step) * step;
  const length = Math.hypot(x, y);
  return { x: anchor.x + Math.cos(angle) * length, y: anchor.y + Math.sin(angle) * length };
}
