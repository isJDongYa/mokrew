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
export interface Rect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export function rect(x: number, y: number, width: number, height: number): Rect {
  return {
    x,
    y,
    width: Math.max(0, width),
    height: Math.max(0, height),
  };
}

export function containsPoint(area: Rect, x: number, y: number): boolean {
  return x >= area.x
    && y >= area.y
    && x < area.x + area.width
    && y < area.y + area.height;
}

export function insetRect(area: Rect, amount: number): Rect {
  return rect(
    area.x + amount,
    area.y + amount,
    Math.max(0, area.width - amount * 2),
    Math.max(0, area.height - amount * 2),
  );
}
