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
export interface VirtualListItem {
  id: string;
  height: number;
  version?: number;
  finished?: boolean;
  render?: (width: number) => string[];
}

export interface VisibleVirtualItem<T extends VirtualListItem = VirtualListItem> {
  item: T;
  index: number;
  startLine: number;
  offsetLine: number;
  visibleHeight: number;
}

export interface VirtualListStateOptions {
  viewportHeight: number;
  scrollOffset?: number;
  selectedIndex?: number;
}

export class VirtualListState {
  viewportHeight: number;
  scrollOffset: number;
  selectedIndex: number;

  constructor(options: VirtualListStateOptions) {
    this.viewportHeight = Math.max(0, Math.floor(options.viewportHeight));
    this.scrollOffset = Math.max(0, Math.floor(options.scrollOffset ?? 0));
    this.selectedIndex = Math.max(0, Math.floor(options.selectedIndex ?? 0));
  }

  updateViewportHeight(height: number): void {
    this.viewportHeight = Math.max(0, Math.floor(height));
  }

  scrollTo(offset: number): void {
    this.scrollOffset = Math.max(0, Math.floor(offset));
  }

  scrollBy(delta: number): void {
    this.scrollTo(this.scrollOffset + delta);
  }

  select(index: number): void {
    this.selectedIndex = Math.max(0, Math.floor(index));
  }

  scrollSelectedIntoView(items: VirtualListItem[]): void {
    const selectedTop = totalHeight(items.slice(0, this.selectedIndex));
    const selectedHeight = Math.max(0, Math.floor(items[this.selectedIndex]?.height ?? 0));
    const selectedBottom = selectedTop + selectedHeight;

    if (selectedTop < this.scrollOffset) {
      this.scrollOffset = selectedTop;
    } else if (selectedBottom > this.scrollOffset + this.viewportHeight) {
      this.scrollOffset = Math.max(0, selectedBottom - this.viewportHeight);
    }
  }
}

export class VirtualListCache {
  private readonly cache = new Map<string, string[]>();

  get(item: VirtualListItem, width: number): string[] | null {
    const value = this.cache.get(cacheKey(item, width));
    return value ? [...value] : null;
  }

  set(item: VirtualListItem, width: number, lines: string[]): void {
    this.cache.set(cacheKey(item, width), [...lines]);
  }

  clear(): void {
    this.cache.clear();
  }
}

export function getVisibleVirtualItems<T extends VirtualListItem>(
  items: T[],
  state: VirtualListState,
): VisibleVirtualItem<T>[] {
  const visible: VisibleVirtualItem<T>[] = [];
  const viewportStart = Math.max(0, state.scrollOffset);
  const viewportEnd = viewportStart + Math.max(0, state.viewportHeight);
  let cursor = 0;

  items.forEach((item, index) => {
    const itemHeight = Math.max(0, Math.floor(item.height));
    const itemStart = cursor;
    const itemEnd = itemStart + itemHeight;
    cursor = itemEnd;

    if (itemHeight <= 0 || itemEnd <= viewportStart || itemStart >= viewportEnd) return;

    const visibleStart = Math.max(itemStart, viewportStart);
    const visibleEnd = Math.min(itemEnd, viewportEnd);
    visible.push({
      item,
      index,
      startLine: itemStart,
      offsetLine: visibleStart - itemStart,
      visibleHeight: visibleEnd - visibleStart,
    });
  });

  return visible;
}

export interface RenderVirtualListOptions {
  width: number;
  cache?: VirtualListCache;
}

export function renderVirtualListItems(items: VirtualListItem[], options: RenderVirtualListOptions): string[] {
  const width = Math.max(0, Math.floor(options.width));
  const output: string[] = [];

  for (const item of items) {
    if (item.finished && options.cache) {
      const cached = options.cache.get(item, width);
      if (cached) {
        output.push(...cached);
        continue;
      }
    }

    const rendered = item.render ? item.render(width) : [item.id];
    if (item.finished && options.cache) {
      options.cache.set(item, width, rendered);
    }
    output.push(...rendered);
  }

  return output;
}

function totalHeight(items: VirtualListItem[]): number {
  return items.reduce((sum, item) => sum + Math.max(0, Math.floor(item.height)), 0);
}

function cacheKey(item: VirtualListItem, width: number): string {
  return `${item.id}:${width}:${item.version ?? 0}`;
}

/** An indexed view of variable-height blocks whose line arrays stay immutable. */
export class LineViewport<T> {
  private readonly range: { lines: readonly T[]; end: number }[] = [];
  get length(): number { return this.range.at(-1)?.end ?? 0 }

  append(lines: readonly T[]): void {
    if (lines.length) this.range.push({ lines, end: this.length + lines.length });
  }

  slice(start: number, end: number): T[] {
    const from = Math.max(0, start);
    const to = Math.min(end, this.length);
    if (from >= to) return [];
    let low = 0;
    let high = this.range.length;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (itemAt(this.range, mid).end <= from) low = mid + 1;
      else high = mid;
    }
    const visible: T[] = [];
    for (let index = low; index < this.range.length; index += 1) {
      const { lines, end: blockEnd } = itemAt(this.range, index);
      const blockStart = blockEnd - lines.length;
      if (blockStart >= to) break;
      for (const line of lines.slice(Math.max(0, from - blockStart), to - blockStart)) visible.push(line);
    }
    return visible;
  }
}


/** Resolve a positive or negative page index into a stable, whole-page window. */
export function pageWindow(length: number, size: number, index: number) {
  const capacity = Math.max(1, size);
  const count = Math.max(1, Math.ceil(length / capacity));
  const page = Math.max(0, Math.min(count - 1, index));
  return { index: page, count, start: page * capacity, end: Math.min(length, (page + 1) * capacity) };
}
