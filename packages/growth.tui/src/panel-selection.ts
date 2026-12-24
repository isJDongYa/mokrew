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
import type { TuiInput, TuiSurface, TuiTextEditor } from '@mokrew/contracts/tui';
import type { Choice } from './view.js';

type Key = Extract<TuiInput, { kind: 'key' }>;
// Some users press the shared +/= key without Shift, as in Echo Code WS.
const forward = new Set(['+', '=', '＋', '＝', '﹢', 'add']);
const backward = new Set(['-', '－', '﹣', '−', 'subtract']);

export function pageKey(event: Key): { step: number; horizontal: boolean; symbol: boolean } | undefined {
  if (event.ctrl || event.meta) return undefined;
  if (event.name === 'pageup' || event.name === 'pagedown') {
    return { step: event.name === 'pagedown' ? 1 : -1, horizontal: Boolean(event.shift), symbol: false };
  }
  const key = event.text ?? event.name;
  if (forward.has(key) || forward.has(event.name)) {
    return { step: 1, horizontal: Boolean(event.alt), symbol: true };
  }
  if (backward.has(key) || backward.has(event.name)) return { step: -1, horizontal: Boolean(event.alt), symbol: true };
  return undefined;
}

export function withInsertion(editor: TuiTextEditor, text: string): string {
  const { start, end } = editor.selection;
  return editor.value.slice(0, start) + text + editor.value.slice(end);
}

export class PanelSelection {
  constructor(public id?: string) {}

  index(items: readonly Choice[]): number {
    const index = items.findIndex(item => item.id === this.id);
    return index >= 0 ? index : items.findIndex(item => !item.disabled);
  }

  selected(items: readonly Choice[]): Choice | undefined {
    return items[this.index(items)];
  }

  move(items: readonly Choice[], step: number, wrap = false): void {
    const start = this.index(items);
    for (let distance = 1; distance <= items.length; distance++) {
      const next = start + step * distance;
      if (!wrap && (next < 0 || next >= items.length)) return;
      const item = items[(next + items.length) % items.length];
      if (item && !item.disabled) { this.id = item.id; return }
    }
  }

  turn(surface: TuiSurface, items: readonly Choice[], size: number, step: number): void {
    const current = Math.floor(Math.max(0, this.index(items)) / size);
    const page = surface.page(items.length, size, current + step);
    if (page.index === current) return;
    const first = items.slice(page.start, page.end).find(item => !item.disabled) ?? items[page.start];
    if (first) this.id = first.id;
  }
}
