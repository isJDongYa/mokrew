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
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';

export function wordInspectorNumber(caption: Caption, value: number, bounds: { min: number; max: number; precision: number },
  label: (caption: Caption) => string, commit: (value: number) => void, restore: () => void): HTMLElement {
  const title = label(caption);
  const row = element('div', 'word-inspector-number');
  const control = input(title, String(value), 'number');
  control.min = String(bounds.min);
  control.max = String(bounds.max);
  control.step = 'any';
  const error = element('div', 'word-inspector-number-error', label(
    [`请输入 ${bounds.min} 至 ${bounds.max} 磅。`, `Enter a value from ${bounds.min} to ${bounds.max} points.`]));
  error.id = 'word-inspector-number-' + crypto.randomUUID();
  error.setAttribute('role', 'status');
  error.hidden = true;
  const unit = element('span', 'muted', 'pt');
  const controls = element('div', 'word-inspector-step-controls');
  const clearError = () => {
    control.removeAttribute('aria-invalid');
    control.removeAttribute('aria-describedby');
    error.hidden = true;
  };
  let submitted = value;
  const apply = (): boolean => {
    const entered = control.valueAsNumber;
    if (!control.validity.valid || !Number.isFinite(entered)) {
      control.setAttribute('aria-invalid', 'true');
      control.setAttribute('aria-describedby', error.id);
      error.hidden = false;
      return false;
    }
    const next = Math.round(entered * bounds.precision) / bounds.precision;
    control.value = String(next);
    clearError();
    if (next !== submitted) {
      submitted = next;
      commit(next);
    }
    return true;
  };
  const step = (direction: number) => {
    const entered = control.valueAsNumber;
    const origin = Number.isFinite(entered) ? entered : submitted;
    const next = Math.min(bounds.max, Math.max(bounds.min, origin + direction * .5));
    control.value = String(Math.round(next * bounds.precision) / bounds.precision);
    clearError();
  };
  for (const [direction, title, icon] of [
    [1, ['增大', 'Increase'], 'chevron-up'], [-1, ['减小', 'Decrease'], 'chevron-down'],
  ] as const) {
    const arrow = button(label(title) + ' ' + label(caption), event => {
      if (event.detail) return;
      step(direction);
      if (apply()) restore();
    }, icon, 'word-inspector-step');
    let held: { pointer: number; before: string; timer: number } | undefined;
    const repeat = () => {
      if (!held || !arrow.isConnected) return;
      step(direction);
      held.timer = window.setTimeout(repeat, 75);
    };
    arrow.addEventListener('pointerdown', event => {
      if (event.button !== 0 || held) return;
      event.preventDefault();
      control.focus({ preventScroll: true });
      held = { pointer: event.pointerId, before: control.value, timer: window.setTimeout(repeat, 420) };
      arrow.setPointerCapture(event.pointerId);
      step(direction);
    });
    arrow.addEventListener('pointerup', event => {
      if (held?.pointer !== event.pointerId) return;
      window.clearTimeout(held.timer);
      held = undefined;
      if (apply()) restore();
    });
    for (const type of ['pointercancel', 'lostpointercapture'] as const) arrow.addEventListener(type, event => {
      if (held?.pointer !== event.pointerId) return;
      window.clearTimeout(held.timer);
      control.value = held.before;
      held = undefined;
    });
    control.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || event.isComposing || !held) return;
      window.clearTimeout(held.timer);
      const pointer = held.pointer;
      held = undefined;
      if (arrow.hasPointerCapture(pointer)) arrow.releasePointerCapture(pointer);
    });
    controls.append(arrow);
  }
  control.addEventListener('input', clearError);
  control.addEventListener('change', () => { if (control.isConnected) apply() });
  control.addEventListener('blur', () => { if (control.isConnected) apply() });
  control.addEventListener('keydown', event => {
    if (event.isComposing) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      control.value = String(submitted);
      clearError();
      restore();
    } else if (event.key === 'Enter') {
      event.preventDefault();
      if (apply()) restore();
    } else if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
      event.preventDefault();
      step(event.key === 'ArrowUp' ? 1 : -1);
    }
  });
  const editor = element('div', 'word-inspector-number-editor');
  editor.append(control, controls);
  row.append(element('span', '', title), editor, unit, error);
  return row;
}
