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
import { rect, type Rect } from './geometry.js';

export type Constraint =
  | { kind: 'length'; value: number }
  | { kind: 'percent'; value: number }
  | { kind: 'fill'; weight: number }
  | { kind: 'min'; value: number };

export type Direction = 'horizontal' | 'vertical';

export function length(value: number): Constraint {
  return { kind: 'length', value: Math.max(0, Math.floor(value)) };
}

export function percent(value: number): Constraint {
  return { kind: 'percent', value: Math.max(0, Math.min(100, value)) };
}

export function fill(weight = 1): Constraint {
  return { kind: 'fill', weight: Math.max(0, weight) };
}

export function min(value: number): Constraint {
  return { kind: 'min', value: Math.max(0, Math.floor(value)) };
}

export function splitHorizontal(area: Rect, constraints: Constraint[]): Rect[] {
  return split(area, 'horizontal', constraints);
}

export function splitVertical(area: Rect, constraints: Constraint[]): Rect[] {
  return split(area, 'vertical', constraints);
}

export function split(area: Rect, direction: Direction, constraints: Constraint[]): Rect[] {
  const total = direction === 'horizontal' ? area.width : area.height;
  const sizes = resolveSizes(total, constraints);
  let cursor = direction === 'horizontal' ? area.x : area.y;

  return sizes.map((size) => {
    const next = direction === 'horizontal'
      ? rect(cursor, area.y, size, area.height)
      : rect(area.x, cursor, area.width, size);
    cursor += size;
    return next;
  });
}

export interface AlignRectOptions {
  width: number;
  height: number;
  horizontal?: 'left' | 'center' | 'right';
  vertical?: 'top' | 'middle' | 'bottom';
}

export function alignRect(parent: Rect, options: AlignRectOptions): Rect {
  const width = Math.min(parent.width, Math.max(0, Math.floor(options.width)));
  const height = Math.min(parent.height, Math.max(0, Math.floor(options.height)));

  const x = options.horizontal === 'right'
    ? parent.x + parent.width - width
    : options.horizontal === 'center'
      ? parent.x + Math.floor((parent.width - width) / 2)
      : parent.x;

  const y = options.vertical === 'bottom'
    ? parent.y + parent.height - height
    : options.vertical === 'middle'
      ? parent.y + Math.floor((parent.height - height) / 2)
      : parent.y;

  return rect(x, y, width, height);
}

function resolveSizes(total: number, constraints: Constraint[]): number[] {
  const sizes = constraints.map(() => 0);
  let fixed = 0;
  let fillWeight = 0;

  constraints.forEach((constraint, index) => {
    if (constraint.kind === 'length' || constraint.kind === 'min') {
      sizes[index] = constraint.value;
      fixed += sizes[index];
    } else if (constraint.kind === 'percent') {
      sizes[index] = Math.floor(total * constraint.value / 100);
      fixed += sizes[index];
    } else {
      fillWeight += constraint.weight;
    }
  });

  let remaining = Math.max(0, total - fixed);
  let lastFillIndex = -1;
  constraints.forEach((constraint, index) => {
    if (constraint.kind === 'fill' && constraint.weight > 0) {
      lastFillIndex = index;
    }
  });

  constraints.forEach((constraint, index) => {
    if (constraint.kind !== 'fill' || constraint.weight <= 0) return;
    const allocation = index === lastFillIndex
      ? remaining
      : Math.floor(remaining * constraint.weight / fillWeight);
    sizes[index] = allocation;
    remaining -= allocation;
    fillWeight -= constraint.weight;
  });

  return clampSizesToTotal(sizes, total);
}

function clampSizesToTotal(sizes: number[], total: number): number[] {
  const clamped = sizes.map((size) => Math.max(0, Math.floor(size)));
  let used = 0;

  return clamped.map((size) => {
    const next = Math.min(size, Math.max(0, total - used));
    used += next;
    return next;
  });
}
