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
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { PageZoomControls, ZoomPoint } from '@mokrew/document/ui/document-pages';
import { button, input } from '@mokrew/workbench/ui/elements';
import { pointerSurfaceDeactivated } from '@mokrew/workbench/ui/pointer-gesture';
import { officeLabel } from '@mokrew/workbench/ui/values';

export function connectSlideZoom(app: Workbench, viewport: HTMLElement, signal: AbortSignal,
  ribbon: HTMLElement | undefined, controls: PageZoomControls) {
  const { tools, smaller, field, larger, slider, change, read } = controls;
  tools.prepend(smaller, field, larger);
  tools.append(slider);
  const upper = ribbon ? input(officeLabel(app, ['显示比例', 'Zoom percentage'])) : undefined;
  const fit = ribbon ? button(officeLabel(app, ['适应窗口', 'Fit to window']), () => change('page'), 'maximize-2') : undefined;
  if (ribbon && upper && fit) {
    upper.dataset.officeCommand = upper.getAttribute('aria-label') ?? '';
    fit.dataset.officeCommand = fit.getAttribute('aria-label') ?? '';
    const choices = button(officeLabel(app, ['显示比例选项', 'Zoom options']), () => {
      const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
      const presets = [400, 200, 100, 66, 50, 33].map(percent =>
        ({ value: String(percent), label: percent + '%' }));
      const { scale, mode } = read();
      const current = String(Math.round(scale * 100));
      app.form(choices, [
        { id: 'mode', label: local('显示比例', 'Zoom'), value: mode === 'page' ? 'fit' : 'custom',
          options: [{ value: 'fit', label: local('最佳', 'Best fit') }, ...presets, { value: 'custom', label: local('自定义', 'Custom') }] },
        { id: 'percent', type: 'number', step: '1', label: local('百分比', 'Percent'), value: current },
      ], values => {
        if (signal.aborted) return;
        if (values.mode === 'fit') return change('page');
        const value = Number(values.mode === 'custom' ? values.percent : values.mode);
        if (!Number.isInteger(value) || value < 10 || value > 400) {
          throw new RangeError(local('请输入 10 到 400 之间的整数。', 'Enter a whole number from 10 to 400.'));
        }
        change(value);
      }, local('确定', 'OK'), undefined, { label: local('显示比例', 'Zoom'), restoreFocus: () => choices.focus() });
      const panel = document.querySelector('.form-popover form');
      const percent = panel?.querySelector('input');
      const select = panel?.querySelector('select');
      if (percent && select) {
        percent.addEventListener('input', () => { select.value = 'custom' });
        select.addEventListener('change', () => {
          if (select.value === 'fit') percent.value = '';
          else if (select.value !== 'custom') percent.value = select.value;
          else percent.focus();
        });
      }
    }, 'chevron-down');
    choices.dataset.officeCommand = choices.getAttribute('aria-label') ?? '';
    choices.setAttribute('aria-haspopup', 'dialog');
    ribbon.replaceChildren(upper, choices, fit);
  }
  viewport.addEventListener('wheel', event => {
    if (event.defaultPrevented || !event.deltaY) return;
    if (event.ctrlKey) {
      event.preventDefault();
      const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? viewport.clientHeight : 1);
      const next = read().scale * 100 * Math.exp(-delta / 300);
      change(Math.max(10, Math.min(400, next)), { x: event.clientX, y: event.clientY });
    } else if (event.shiftKey && !event.deltaX) {
      event.preventDefault();
      const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? viewport.clientWidth : 1);
      viewport.scrollBy({ left: delta, behavior: 'instant' });
    }
  }, { signal, passive: false });
  let pinch: { center: ZoomPoint; distance: number } | undefined;
  const measure = (touches: TouchList) => {
    if (touches.length !== 2) return;
    const first = itemAt(touches, 0), second = itemAt(touches, 1);
    return { center: { x: (first.clientX + second.clientX) / 2, y: (first.clientY + second.clientY) / 2 },
      distance: Math.max(1, Math.hypot(first.clientX - second.clientX, first.clientY - second.clientY)) };
  };
  viewport.addEventListener('touchstart', event => {
    pinch = undefined;
    const touches = [...event.touches];
    const target = touches[0]?.target;
    const surface = target instanceof Element ? target.closest('[data-pointer-surface]') : undefined;
    if (!surface || touches.some(touch => !(touch.target instanceof Element) || !surface.contains(touch.target)
      || touch.target.closest('input, textarea, button, select, [contenteditable="true"]'))) return;
    pinch = measure(event.touches);
    if (!pinch) return;
    event.preventDefault();
    surface.dispatchEvent(new Event(pointerSurfaceDeactivated));
  }, { signal, passive: false });
  viewport.addEventListener('touchmove', event => {
    if (!pinch) return;
    const next = measure(event.touches);
    if (!next) return;
    event.preventDefault();
    change(read().scale * 100 * next.distance / pinch.distance, pinch.center);
    viewport.scrollBy({ left: pinch.center.x - next.center.x, top: pinch.center.y - next.center.y, behavior: 'instant' });
    pinch = next;
  }, { signal, passive: false });
  const endPinch = () => { pinch = undefined };
  viewport.addEventListener('touchend', endPinch, { signal });
  viewport.addEventListener('touchcancel', endPinch, { signal });
  return {
    ...(upper ? { extraField: upper } : {}),
    sync() { fit?.setAttribute('aria-pressed', String(read().mode === 'page')) },
  };
}
