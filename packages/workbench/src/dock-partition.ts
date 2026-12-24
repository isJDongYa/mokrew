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
import { isObject, itemAt } from '@mokrew/contracts/field-values';
import { canvas, extent } from './workbench.js';
import type { Direction, Rect } from './workbench.js';
import type { DockNumber, OccupiedDock, WindowDock } from './window-layout.js';

// A leaf keeps its place even while it has no window. Only the rectangles of
// occupied leaves are projected onto the canvas.
export type Partition = DockNumber | {
  axis: 'x' | 'y';
  share: number;
  first: Partition;
  second: Partition;
};

export const minimumSpan = 600;

export function defaultPartition(sideWidth: number): Partition {
  return { axis: 'x', share: sideWidth / extent, first: 1, second: {
    axis: 'x', share: .55, first: 2, second: { axis: 'y', share: .68, first: 3, second: 4 },
  } };
}

export function contains(node: Partition, id: DockNumber): boolean {
  return typeof node === 'number' ? node === id : contains(node.first, id) || contains(node.second, id);
}

export function validPartition(root: unknown, docks: WindowDock[]): root is Partition {
  const seen = new Set<number>();
  function visit(node: unknown, depth: number): boolean {
    if (depth >= docks.length) return false;
    if (typeof node === 'number') {
      if (docks[node - 1]?.id !== node || seen.has(node)) return false;
      seen.add(node);
      return true;
    }
    return isObject(node) && (node.axis === 'x' || node.axis === 'y') && typeof node.share === 'number' && Number.isFinite(node.share)
      && node.share > 0 && node.share < 1 && visit(node.first, depth + 1) && visit(node.second, depth + 1);
  }
  return visit(root, 0) && docks.every(dock => seen.has(dock.id) || dock.id > 4 && !dock.window);
}

function without(node: Partition, id: DockNumber): Partition | undefined {
  if (typeof node === 'number') return node === id ? undefined : node;
  const first = without(node.first, id);
  const second = without(node.second, id);
  if (!first || !second) return first ?? second;
  return { ...node, first, second };
}

export function splitPartition(root: Partition, anchor: DockNumber, id: DockNumber,
  direction: Direction): Partition {
  const before = direction === 'left' || direction === 'up';
  const axis = direction === 'left' || direction === 'right' ? 'x' : 'y';
  function insert(node: Partition): Partition {
    if (typeof node !== 'number') return { ...node, first: insert(node.first), second: insert(node.second) };
    if (node !== anchor) return node;
    return { axis, share: .5, first: before ? id : anchor, second: before ? anchor : id };
  }
  return insert(without(root, id) ?? anchor);
}

type Size = Pick<Rect, 'width' | 'height'>;
export function projectPartition(root: Partition, docks: WindowDock[]): OccupiedDock[] {
  const visible: OccupiedDock[] = [];
  const sizes = new Map<Partition, Size>();
  function measure(node: Partition): Size | undefined {
    let size: Size | undefined;
    if (typeof node === 'number') {
      if (itemAt(docks, node - 1).window) size = { width: minimumSpan, height: minimumSpan };
    } else {
      const a = measure(node.first), b = measure(node.second);
      if (!a || !b) size = a ?? b;
      else size = node.axis === 'x'
        ? { width: a.width + b.width, height: Math.max(a.height, b.height) }
        : { width: Math.max(a.width, b.width), height: a.height + b.height };
    }
    if (size) sizes.set(node, size);
    return size;
  }
  function place(node: Partition, rect: Rect): void {
    if (typeof node === 'number') {
      const window = itemAt(docks, node - 1).window;
      if (window) visible.push({ id: node, window, rect });
      return;
    }
    const a = sizes.get(node.first), b = sizes.get(node.second);
    if (!a) return place(node.second, rect);
    if (!b) return place(node.first, rect);
    const span = node.axis === 'x' ? 'width' : 'height';
    const length = Math.max(a[span], Math.min(rect[span] - b[span], Math.round(rect[span] * node.share)));
    place(node.first, { ...rect, [span]: length });
    place(node.second, { ...rect, [node.axis]: rect[node.axis] + length, [span]: rect[span] - length });
  }
  if (measure(root)) place(root, { ...canvas });
  return visible.sort((a, b) => a.id - b.id);
}

// When a straight cut becomes two independently sized segments, keep each
// folded sibling next to the smallest group containing its visible neighbours.
function keepFolded(previous: Partition, result: Partition, visible: OccupiedDock[]): Partition {
  if (typeof previous === 'number') return result;
  const first = visible.filter(d => contains(previous.first, d.id));
  const second = visible.filter(d => contains(previous.second, d.id));
  if (first.length && second.length) {
    return keepFolded(previous.second, keepFolded(previous.first, result, first), second);
  }
  const side = first.length ? 'first' : 'second';
  const attach = (node: Partition): Partition => {
    if (typeof node !== 'number') {
      for (const key of ['first', 'second'] as const) {
        if (visible.every(d => contains(node[key], d.id))) return { ...node, [key]: attach(node[key]) };
      }
    }
    return { ...previous, [side]: keepFolded(previous[side], node, visible) };
  };
  return attach(result);
}

// Preserve every split still represented by the resized rectangles. In a
// four-way junction a drag can move just the lower half of a vertical edge.
export function resizedPartition(node: Partition, docks: OccupiedDock[], rect: Rect = canvas): Partition {
  if (typeof node === 'number' || docks.length < 2) return node;
  const a = docks.filter(d => contains(node.first, d.id));
  const b = docks.filter(d => contains(node.second, d.id));
  if (!a.length) return { ...node, second: resizedPartition(node.second, b, rect) };
  if (!b.length) return { ...node, first: resizedPartition(node.first, a, rect) };
  const axis = node.axis, span = axis === 'x' ? 'width' : 'height';
  const cut = Math.min(...b.map(d => d.rect[axis]));
  if (a.some(d => d.rect[axis] + d.rect[span] > cut)) {
    const rebuilt = partitionFromRects(docks, rect);
    return rebuilt ? keepFolded(node, rebuilt, docks) : node;
  }
  const length = cut - rect[axis];
  return { axis, share: Math.round(rect[span] * node.share) === length ? node.share : length / rect[span],
    first: resizedPartition(node.first, a, { ...rect, [span]: length }),
    second: resizedPartition(node.second, b, { ...rect, [axis]: cut, [span]: rect[span] - length }) };
}

// Find continuous cuts after a segmented divider changes direction.
function partitionFromRects(docks: OccupiedDock[], rect: Rect): Partition | undefined {
  if (docks.length < 2) return docks[0]?.id;
  for (const axis of ['x', 'y'] as const) {
    const span = axis === 'x' ? 'width' : 'height';
    for (const cut of [...new Set(docks.map(item => item.rect[axis]))].sort((a, b) => a - b)) {
      if (cut <= rect[axis] || docks.some(item => item.rect[axis] < cut && item.rect[axis] + item.rect[span] > cut)) continue;
      const length = cut - rect[axis];
      const first = partitionFromRects(docks.filter(item => item.rect[axis] < cut), { ...rect, [span]: length });
      const second = partitionFromRects(docks.filter(item => item.rect[axis] >= cut),
        { ...rect, [axis]: cut, [span]: rect[span] - length });
      if (first && second) return { axis, share: length / rect[span], first, second };
    }
  }
  return undefined;
}
