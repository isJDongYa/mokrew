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
import { button, element } from '@mokrew/workbench/ui/elements';

export type WordMarginSide = 'top' | 'right' | 'bottom' | 'left' | 'header' | 'footer';
export type WordRulerMargin = { points: number; maximum: number; physical?: number; preview?: (points?: number) => void; commit: (points: number) => void };

export function wordRulerMargins(horizontal: HTMLElement, vertical: HTMLElement, viewport: HTMLElement,
  page: () => HTMLElement | undefined, values: (side: WordMarginSide) => WordRulerMargin | undefined,
  labels: Record<WordMarginSide, string>, limitLabel: string, signal: AbortSignal) {
  const site = (side: WordMarginSide) => side === 'left' || side === 'right' ? horizontal : vertical;
  const direction = (side: WordMarginSide) => side === 'right' || side === 'bottom' || side === 'footer' ? -1 : 1;
  const coordinate = (event: PointerEvent, side: WordMarginSide) => site(side) === vertical ? event.clientY : event.clientX;
  const guide = element('div', 'word-ruler-guide word-margin-guide');
  const measure = element('span', 'word-table-resize-value');
  guide.append(measure);
  guide.setAttribute('aria-hidden', 'true');
  let gesture: { side: WordMarginSide; pointer: number; start: number; points: number; origin: WordRulerMargin;
    active: boolean; limited: boolean } | undefined;
  let scale = 1;
  const clamp = (point: number, target: WordRulerMargin) => Math.max(0, Math.min(target.maximum, Math.round(point * 2) / 2));
  const sides: WordMarginSide[] = ['top','right','bottom','left','header','footer'];
  const handles = sides.map(side => {
    const title = labels[side];
    const control = button(title, () => {}, undefined, 'word-ruler-margin');
    control.textContent = '';
    control.dataset.wordRulerMargin = side;
    control.setAttribute('role', 'slider');
    control.setAttribute('aria-valuemin', '0');
    control.setAttribute('aria-orientation', site(side) === vertical ? 'vertical' : 'horizontal');
    site(side).append(control);
    control.addEventListener('pointerdown', event => {
      const target = values(side);
      if (!target || gesture || event.button !== 0) return;
      event.stopPropagation();
      event.preventDefault();
      control.focus({ preventScroll: true });
      gesture = { side, pointer: event.pointerId, start: coordinate(event, side), points: target.points,
        origin: target, active: false, limited: false };
    }, { signal });
    control.addEventListener('keydown', event => {
      const target = values(side);
      const forward = site(side) === vertical ? 'ArrowDown' : 'ArrowRight';
      const backward = site(side) === vertical ? 'ArrowUp' : 'ArrowLeft';
      if (!target || event.isComposing || event.key !== forward && event.key !== backward) return;
      event.preventDefault();
      const delta = (event.key === forward ? 1 : -1) * direction(side) * (event.shiftKey ? 6 : 1);
      const next = clamp(target.points + delta, target);
      if (next !== target.points) target.commit(next);
    }, { signal });
    return [side, control] as const;
  });
  function update(nextScale = scale): void {
    scale = nextScale;
    const paper = page();
    const bounds = paper?.getBoundingClientRect();
    const styles = paper && getComputedStyle(paper);
    for (const [side, handle] of handles) {
      const current = gesture?.side === side ? gesture : undefined;
      const target = current?.origin ?? values(side);
      handle.hidden = !target || !bounds || !styles;
      if (!target || !bounds || !styles) continue;
      const y = site(side) === vertical;
      const start = direction(side) === 1;
      const value = current?.points ?? target.points;
      const physical = (target.physical ?? (parseFloat(styles.getPropertyValue('--page-' + side)) || 0)) + (value - target.points) * 4 / 3;
      const offset = start ? physical * scale : (y ? bounds.height : bounds.width) - physical * scale;
      handle.style[y ? 'top' : 'left'] = offset + 'px';
      handle.setAttribute('aria-valuenow', String(value));
      handle.setAttribute('aria-valuemax', String(target.maximum));
      const readout = value + ' pt' + (current?.limited ? ' · ' + limitLabel : '');
      handle.setAttribute('aria-valuetext', readout);
      if (current?.active) {
        const frame = viewport.getBoundingClientRect();
        guide.dataset.axis = y ? 'y' : 'x';
        Object.assign(guide.style, {
          left: (y ? frame.left : bounds.left + offset) + 'px',
          top: (y ? bounds.top + offset : frame.top) + 'px',
          width: (y ? frame.width : 1) + 'px',
          height: (y ? 1 : frame.height) + 'px',
        });
        guide.toggleAttribute('data-word-limit', current.limited);
        measure.textContent = readout;
      }
    }
  }
  function stop(): typeof gesture {
    const active = gesture;
    gesture = undefined;
    guide.remove();
    if (active?.active) active.origin.preview?.();
    if (active && site(active.side).hasPointerCapture(active.pointer)) site(active.side).releasePointerCapture(active.pointer);
    if (!signal.aborted) update();
    return active;
  }
  window.addEventListener('pointermove', event => {
    if (!gesture || event.pointerId !== gesture.pointer) return;
    const delta = coordinate(event, gesture.side) - gesture.start;
    if (!gesture.active) {
      if (Math.abs(delta) < 4) return;
      gesture.active = true;
      site(gesture.side).setPointerCapture(gesture.pointer);
      viewport.append(guide);
    }
    event.stopPropagation();
    event.preventDefault();
    const proposed = gesture.origin.points + delta * .75 / scale * direction(gesture.side);
    gesture.points = clamp(proposed, gesture.origin);
    gesture.limited = proposed < 0 || proposed > gesture.origin.maximum;
    gesture.origin.preview?.(gesture.points);
    update();
  }, { signal, capture: true });
  window.addEventListener('pointerup', event => {
    if (gesture?.pointer !== event.pointerId) return;
    event.stopPropagation();
    const active = stop();
    if (active?.active && active.points !== active.origin.points) active.origin.commit(active.points);
  }, { signal, capture: true });
  for (const node of [horizontal, vertical]) node.addEventListener('lostpointercapture', event => {
    if (gesture?.pointer === event.pointerId) stop();
  }, { signal });
  window.addEventListener('pointercancel', stop, { signal });
  window.addEventListener('blur', stop, { signal });
  window.addEventListener('keydown', event => {
    if (!gesture || event.isComposing || event.key !== 'Escape') return;
    event.preventDefault();
    event.stopImmediatePropagation();
    stop();
  }, { signal, capture: true });
  signal.addEventListener('abort', stop, { once: true });
  return update;
}
