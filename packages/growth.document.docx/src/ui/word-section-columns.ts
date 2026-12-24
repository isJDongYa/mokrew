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
import { button, element } from '@mokrew/workbench/ui/elements';

type ColumnSize = { width: number; spacing?: number };
export type WordSectionColumns = {
  current: () => HTMLElement | undefined;
  editable: (band: HTMLElement) => boolean;
  label: (index: number) => string;
  commit: (band: HTMLElement, columns: ColumnSize[]) => void;
};

export function mountWordSectionColumns(track: HTMLElement, viewport: HTMLElement, signal: AbortSignal, options: WordSectionColumns) {
  const content = (band: HTMLElement) => [...band.querySelectorAll<HTMLElement>(':scope > .word-column')];
  const guide = element('div', 'word-ruler-guide word-section-column-guide');
  const value = element('span', 'word-table-resize-value');
  guide.setAttribute('aria-hidden', 'true');
  guide.append(value);
  let rulerBand: HTMLElement | undefined;
  let frame = 0;
  const rulerButtons = element('div', 'word-section-column-ruler');
  track.append(rulerButtons);
  let drag: { pointer: number; handle: HTMLButtonElement; band: HTMLElement; index: number; start: number; delta: number;
    sizes: ColumnSize[]; scale: number; moving: boolean } | undefined;

  function dimensions(band: HTMLElement): ColumnSize[] {
    return content(band).map((column, index, all) => ({ width: parseFloat(column.style.inlineSize) * .75,
      ...(index < all.length - 1 ? { spacing: (parseFloat(column.style.marginInlineEnd) || 0) * .75 } : {}) }));
  }
  function adjustment(sizes: ColumnSize[], index: number, change: number): number {
    const before = itemAt(sizes, index).width;
    const after = itemAt(sizes, index + 1).width;
    return Math.max(Math.min(24, before) - before, Math.min(after - Math.min(24, after), Math.round(change * 2) / 2));
  }
  function apply(band: HTMLElement, sizes: ColumnSize[], index: number, change: number): void {
    if (!change || !options.editable(band) || !band.isConnected) return;
    options.commit(band, sizes.map((column, offset) => ({ ...column,
      width: column.width + (offset === index ? change : offset === index + 1 ? -change : 0) })));
  }
  function make(band: HTMLElement, index: number, ruler: boolean): HTMLButtonElement {
    const handle = button(options.label(index + 1), () => {}, undefined, ruler ? 'word-section-ruler-divider' : 'word-section-column-divider');
    handle.textContent = '';
    handle.dataset.wordSectionColumnBoundary = String(index);
    handle.contentEditable = 'false';
    if (!ruler) handle.tabIndex = -1;
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0 || drag || !options.editable(band)) return;
      const paper = band.closest<HTMLElement>('.office-page');
      const scale = paper && paper.getBoundingClientRect().width / paper.offsetWidth;
      if (!scale) return;
      event.preventDefault();
      event.stopPropagation();
      drag = { pointer: event.pointerId, handle, band, index, start: event.clientX, delta: 0, moving: false, sizes: dimensions(band), scale };
    }, { signal });
    handle.addEventListener('keydown', event => {
      if (event.isComposing || event.key !== 'ArrowLeft' && event.key !== 'ArrowRight') return;
      event.preventDefault();
      event.stopPropagation();
      const sizes = dimensions(band);
      const change = (event.key === 'ArrowLeft' ? -1 : 1) * (event.shiftKey ? 6 : 1);
      apply(band, sizes, index, adjustment(sizes, index, change));
    }, { signal });
    handle.addEventListener('lostpointercapture', finish, { signal });
    return handle;
  }
  function paintRuler(): void {
    const current = options.current();
    if (rulerBand !== current) {
      rulerBand = current;
      rulerButtons.replaceChildren(...(current && options.editable(current)
        ? content(current).slice(0, -1).map((_, index) => make(current, index, true)) : []));
    }
    if (!current) return;
    const rail = track.getBoundingClientRect();
    const columns = content(current);
    for (const [index, column] of columns.slice(0, -1).entries()) {
      const next = itemAt(columns, index + 1);
      const left = column.getBoundingClientRect().right;
      const right = next.getBoundingClientRect().left;
      const control = rulerButtons.children[index];
      if (control instanceof HTMLElement) control.style.left = ((left + right) / 2 - rail.left) + 'px';
    }
  }
  for (const band of viewport.querySelectorAll<HTMLElement>('.word-section-flow[data-word-section]')) {
    if (!options.editable(band)) continue;
    const sizes = dimensions(band);
    let left = 0;
    for (const [index, size] of sizes.slice(0, -1).entries()) {
      const gap = size.spacing ?? 0;
      left += size.width;
      if (gap >= 4) {
        const handle = make(band, index, false);
        handle.style.left = ((left + gap / 2) * 4 / 3) + 'px';
        handle.style.inlineSize = Math.min(10, gap * 4 / 3) + 'px';
        band.append(handle);
      }
      left += gap;
    }
  }
  function finish(): typeof drag {
    const previous = drag;
    drag = undefined;
    cancelAnimationFrame(frame);
    frame = 0;
    guide.remove();
    if (previous?.handle.hasPointerCapture(previous.pointer)) previous.handle.releasePointerCapture(previous.pointer);
    return previous;
  }
  function paintGuide(): void {
    frame = 0;
    const gesture = drag;
    if (!gesture?.moving) return;
    const paper = gesture.band.getBoundingClientRect(), view = viewport.getBoundingClientRect();
    const at = gesture.handle.getBoundingClientRect();
    const top = Math.max(paper.top, view.top);
    const bottom = Math.min(paper.bottom, view.bottom);
    Object.assign(guide.style, { left: (at.left + at.width / 2 + gesture.delta * 4 / 3 * gesture.scale) + 'px',
      top: top + 'px', height: Math.max(0, bottom - top) + 'px' });
    const left = itemAt(gesture.sizes, gesture.index).width + gesture.delta;
    const right = itemAt(gesture.sizes, gesture.index + 1).width - gesture.delta;
    value.textContent = left.toFixed(1) + ' pt / ' + right.toFixed(1) + ' pt';
  }
  window.addEventListener('pointermove', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    const gesture = drag;
    if (!options.editable(gesture.band) || !gesture.band.isConnected) { finish(); return }
    const delta = event.clientX - gesture.start;
    if (!gesture.moving) {
      if (Math.abs(delta) < 4) return;
      gesture.moving = true;
      gesture.handle.setPointerCapture(gesture.pointer);
      viewport.append(guide);
    }
    event.preventDefault();
    event.stopPropagation();
    gesture.delta = adjustment(gesture.sizes, gesture.index, delta * .75 / gesture.scale);
    if (!frame) frame = requestAnimationFrame(paintGuide);
  }, { signal, capture: true });
  window.addEventListener('pointerup', event => {
    if (event.pointerId !== drag?.pointer) return;
    const result = finish();
    if (!result?.moving) return;
    event.preventDefault();
    event.stopPropagation();
    apply(result.band, result.sizes, result.index, result.delta);
  }, { signal, capture: true });
  window.addEventListener('pointercancel', finish, { signal });
  window.addEventListener('blur', finish, { signal });
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || !drag) return;
    event.preventDefault();
    event.stopPropagation();
    finish();
  }, { signal, capture: true });
  signal.addEventListener('abort', finish, { once: true });
  return paintRuler;
}
