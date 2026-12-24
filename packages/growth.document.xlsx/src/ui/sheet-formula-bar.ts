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
import { button, element, updateIconButton } from '@mokrew/workbench/ui/elements';

const collapsed = 27;
const expanded = 77;

export function installSheetFormulaBarResize(formula: HTMLElement, control: HTMLTextAreaElement, worksheet: HTMLElement,
  storage: string, language: string, signal: AbortSignal, resized: () => void): void {
  const zh = language.startsWith('zh');
  const caption = (open: boolean) => open ? (zh ? '收起公式栏' : 'Collapse formula bar')
    : (zh ? '展开公式栏' : 'Expand formula bar');
  const stored = Number(localStorage.getItem(storage));
  let requested = Number.isFinite(stored) && stored >= collapsed ? stored : collapsed;
  const lastHeight = storage + ':previous-height';
  const past = Number(localStorage.getItem(lastHeight));
  let expandedHeight = past > collapsed && Number.isFinite(past) ? past : expanded;
  let previousHeight = collapsed;
  let drag: { pointer: number; start: number; height: number } | undefined;
  const toggle = button('', () => setHeight(requested > collapsed ? collapsed : expandedHeight, true),
    'chevron-down', 'worksheet-formula-toggle');
  const handle = element('div', 'worksheet-formula-resize');
  handle.tabIndex = 0;
  handle.setAttribute('role', 'separator');
  handle.setAttribute('aria-orientation', 'horizontal');
  handle.setAttribute('aria-label', zh ? '调整公式栏高度' : 'Resize formula bar');
  for (const node of [toggle, handle]) node.setAttribute('aria-controls', control.id);
  formula.append(toggle, handle);
  const limit = () => Math.max(collapsed, Math.min(224, worksheet.clientHeight - 85));

  function render(): void {
    const height = Math.min(requested, limit());
    const open = height > collapsed;
    const label = caption(requested > collapsed);
    if (toggle.getAttribute('aria-label') !== label) updateIconButton(toggle, label, requested > collapsed ? 'chevron-up' : 'chevron-down');
    toggle.setAttribute('aria-expanded', String(open));
    handle.setAttribute('aria-valuemin', String(collapsed));
    handle.setAttribute('aria-valuemax', String(limit()));
    handle.setAttribute('aria-valuenow', String(height));
    formula.toggleAttribute('data-expanded', open);
    control.wrap = open ? 'soft' : 'off';
    formula.style.setProperty('--worksheet-formula-height', height + 'px');
    if (height === previousHeight) return;
    previousHeight = height;
    resized();
  }
  function setHeight(height: number, save = false): void {
    requested = Math.max(collapsed, Math.round(height));
    if (save) {
      localStorage.setItem(storage, String(requested));
      if (requested > collapsed) {
        expandedHeight = requested;
        localStorage.setItem(lastHeight, String(expandedHeight));
      }
    }
    render();
  }
  toggle.addEventListener('pointerdown', event => event.preventDefault());
  handle.addEventListener('pointerdown', event => {
    if (event.button !== 0 || drag) return;
    event.preventDefault();
    drag = { pointer: event.pointerId, start: event.clientY, height: requested };
    handle.setPointerCapture(event.pointerId);
    formula.setAttribute('data-resizing', '');
  });
  handle.addEventListener('pointermove', event => {
    if (drag?.pointer !== event.pointerId) return;
    setHeight(Math.min(limit(), drag.height + event.clientY - drag.start));
  });
  function finish(keep: boolean): void {
    if (!drag) return;
    const { pointer, height } = drag;
    drag = undefined;
    formula.removeAttribute('data-resizing');
    setHeight(keep ? requested : height, keep);
    if (handle.hasPointerCapture(pointer)) handle.releasePointerCapture(pointer);
  }
  handle.addEventListener('pointerup', event => { if (event.pointerId === drag?.pointer) finish(true) });
  for (const name of ['pointercancel', 'lostpointercapture']) handle.addEventListener(name, () => finish(false));
  worksheet.addEventListener('keydown', event => {
    if (!drag || event.key !== 'Escape') return;
    event.preventDefault();
    event.stopPropagation();
    finish(false);
  }, { capture: true, signal });
  handle.addEventListener('keydown', event => {
    if (!['ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) return;
    event.preventDefault();
    const height = event.key === 'Home' ? collapsed : event.key === 'End' ? limit()
      : Math.min(limit(), previousHeight + (event.key === 'ArrowUp' ? -16 : 16));
    setHeight(height, true);
  });
  render();
  const observer = new ResizeObserver(render);
  observer.observe(worksheet);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
}
