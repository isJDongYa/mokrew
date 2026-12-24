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

export function createRailMore(label: string) {
  const root = element('div', 'rail-more');
  const strip = element('div', 'rail-strip');
  strip.id = 'rail-extra-windows';
  strip.hidden = true;
  strip.setAttribute('role', 'toolbar');
  strip.setAttribute('aria-orientation', 'vertical');
  strip.setAttribute('aria-label', label);
  const trigger = button(label, event => {
    if (pinned) { close(); return }
    open();
    pinned = true;
    if (!event.detail) items()[0]?.focus();
  }, 'ellipsis');
  delete trigger.dataset.hint;
  trigger.dataset.railView = 'more';
  trigger.setAttribute('aria-expanded', 'false');
  trigger.setAttribute('aria-controls', strip.id);
  root.append(trigger, strip);

  let pinned = false;
  let leaveTimer: number | undefined;
  let listeners: AbortController | undefined;
  const items = () => [...strip.querySelectorAll<HTMLButtonElement>('button:enabled')];

  function close() {
    window.clearTimeout(leaveTimer);
    if (strip.hidden) return;
    listeners?.abort();
    listeners = undefined;
    pinned = false;
    trigger.setAttribute('aria-expanded', 'false');
    if (strip.contains(document.activeElement)) trigger.focus({ preventScroll: true });
    strip.hidden = true;
  }

  function open() {
    window.clearTimeout(leaveTimer);
    if (!strip.hidden) return;
    trigger.setAttribute('aria-expanded', 'true');
    strip.hidden = false;
    listeners = new AbortController();
    const options = { capture: true, signal: listeners.signal };
    const outside = (event: Event) => { if (!event.composedPath().includes(root)) close() };
    document.addEventListener('pointerdown', outside, options);
    document.addEventListener('focusin', outside, options);
    window.addEventListener('blur', close, { signal: listeners.signal });
    document.addEventListener('keydown', event => {
      if (event.key !== 'Escape' || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      close();
    }, options);
  }

  root.addEventListener('pointerenter', event => {
    if (event.pointerType === 'mouse' && !event.buttons) open();
  });
  root.addEventListener('pointerleave', event => {
    if (event.pointerType !== 'mouse' || strip.hidden || pinned || strip.contains(document.activeElement)) return;
    leaveTimer = window.setTimeout(close, 180);
  });
  root.addEventListener('keydown', event => {
    if (event.isComposing || event.altKey || event.metaKey || event.ctrlKey || event.shiftKey) return;
    const buttons = items();
    const current = buttons.findIndex(item => item === event.target);
    let next: number;
    switch (event.key) {
      case 'ArrowLeft':
        if (!strip.hidden) { event.preventDefault(); close() }
        return;
      case 'ArrowRight': case 'Home': next = 0; break;
      case 'End': next = buttons.length - 1; break;
      case 'ArrowUp': next = current <= 0 ? buttons.length - 1 : current - 1; break;
      case 'ArrowDown': next = (current + 1) % buttons.length; break;
      default: return;
    }
    event.preventDefault();
    open();
    buttons[next]?.focus();
  });
  return { root, trigger, strip, close };
}
