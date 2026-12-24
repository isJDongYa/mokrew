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
import { optionalField } from '@mokrew/contracts/field-values';
import {element} from '@mokrew/workbench/ui/elements';

type PaneWidth = {
  key(): string;
  label(): string;
  className: string;
  property: string;
  limitProperty?: string;
  side: 'start' | 'end';
  pointerFocus: 'separator' | 'preserve';
  minWidth: number;
  maxWidth(available: number): number;
};

export function mountPaneWidth(workspace: HTMLElement, pane: HTMLElement, signal: AbortSignal, options: PaneWidth) {
  const {minWidth, side, property} = options;
  const maxWidth = () => Math.max(minWidth, Math.floor(options.maxWidth(workspace.clientWidth)));
  const direction = () => (getComputedStyle(workspace).direction === 'rtl' ? -1 : 1) * (side === 'start' ? 1 : -1);
  const separator = element('div', options.className);
  let requested: number | undefined;
  let key: string | undefined;
  let drag: { pointer: number; start: number; from: number; previous?: number; direction: number } | undefined;
  pane.id ||= 'document-pane-' + crypto.randomUUID();
  separator.tabIndex = 0;
  separator.hidden = true;
  separator.setAttribute('role', 'separator');
  separator.setAttribute('aria-label', options.label());
  separator.setAttribute('aria-orientation', 'vertical');
  separator.setAttribute('aria-controls', pane.id);
  separator.setAttribute('aria-valuemin', String(minWidth));
  if (side === 'start') pane.after(separator);
  else pane.before(separator);

  function paint(): void {
    const maximum = maxWidth();
    if (options.limitProperty) pane.style.setProperty(options.limitProperty, maximum + 'px');
    if (requested) pane.style.setProperty(property, Math.max(minWidth, Math.min(requested, maximum)) + 'px');
    else pane.style.removeProperty(property);
    separator.setAttribute('aria-valuemax', String(maximum));
    separator.setAttribute('aria-valuenow', String(Math.round(pane.getBoundingClientRect().width)));
  }

  function resize(width: number): void {
    requested = Math.round(Math.max(minWidth, Math.min(maxWidth(), width)));
    paint();
  }
  function finish(cancel = false): void {
    if (!drag) return;
    const { pointer, previous } = drag;
    drag = undefined;
    if (cancel) {
      requested = previous;
      paint();
    } else if (requested !== undefined && key) localStorage.setItem(key, String(requested));
    if (separator.hasPointerCapture(pointer)) separator.releasePointerCapture(pointer);
  }
  const observer = new ResizeObserver(() => { if (!separator.hidden) paint() });
  observer.observe(workspace);
  signal.addEventListener('abort', () => { finish(true); observer.disconnect() }, { once: true });
  separator.addEventListener('pointerdown', event => {
    if (event.button !== 0 || drag) return;
    event.preventDefault();
    if (options.pointerFocus === 'separator') separator.focus({ preventScroll: true });
    separator.setPointerCapture(event.pointerId);
    drag = { pointer: event.pointerId, start: event.clientX, from: pane.getBoundingClientRect().width, ...optionalField('previous', requested),
      direction: direction() };
  }, { signal });
  separator.addEventListener('pointermove', event => {
    if (drag?.pointer === event.pointerId) resize(drag.from + (event.clientX - drag.start) * drag.direction);
  }, { signal });
  separator.addEventListener('pointerup', event => { if (drag?.pointer === event.pointerId) finish() }, { signal });
  separator.addEventListener('pointercancel', event => { if (drag?.pointer === event.pointerId) finish(true) }, { signal });
  separator.addEventListener('lostpointercapture', event => { if (drag?.pointer === event.pointerId) finish(true) }, { signal });
  separator.addEventListener('keydown', event => {
    if (event.key === 'Escape' && drag) {
      event.preventDefault();
      finish(true);
      return;
    }
    const sign = direction();
    const width = pane.getBoundingClientRect().width;
    const sizes: Record<string, number> = { Home: minWidth, End: maxWidth(),
      ArrowLeft: width - 16 * sign, ArrowRight: width + 16 * sign };
    const size = sizes[event.key];
    if (typeof size !== 'number' || event.isComposing || drag || !key) return;
    event.preventDefault();
    resize(size);
    localStorage.setItem(key, String(requested));
  }, { signal });
  return (visible: boolean) => {
    separator.setAttribute('aria-label', options.label());
    if (!visible) {
      finish(true);
      separator.hidden = true;
      return;
    }
    const next = options.key();
    if (!separator.hidden && next === key) return;
    finish(true);
    key = next;
    const value = Number(localStorage.getItem(key));
    requested = Number.isFinite(value) && value > 0 ? value : undefined;
    separator.hidden = false;
    paint();
  };
}
