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
import { element } from '@mokrew/workbench/ui/elements';
import type { WordPaperPoint, WordPaperRange } from './word-paper-input.js';
import { wordSourceOffset } from './word/render/word-paragraph-flow.js';

export function mountWordTextDrag<T extends { range: WordPaperRange }>(root: HTMLElement, signal: AbortSignal, options: {
  start: () => T | undefined;
  writable: (id: string, source: T) => boolean;
  contains: (source: T, target: WordPaperPoint) => boolean;
  collapse: (target: WordPaperPoint) => void;
  drop: (source: T, target: WordPaperPoint, copy: boolean) => void;
}): void {
  const guide = element('div', 'word-text-drop-caret');
  guide.setAttribute('aria-hidden', 'true');
  const view = root.ownerDocument.defaultView ?? window;
  const mac = view.navigator.platform.startsWith('Mac');
  let gesture: { source: T; start: PointerEvent; pointer: PointerEvent; moved: boolean } | undefined;
  let pressed: PointerEvent | undefined;
  let frame = 0;
  const copies = (event: PointerEvent) => mac ? event.altKey : event.ctrlKey;

  function location(event: PointerEvent, source: T, allowSource = false) {
    const position = root.ownerDocument.caretRangeFromPoint(event.clientX, event.clientY);
    const owner = position?.startContainer.parentElement?.closest<HTMLElement>('p[data-word-paper-text]');
    const paragraphId = owner?.dataset.paragraph;
    if (!owner || !position || !paragraphId || !root.contains(owner) || !options.writable(paragraphId, source)) return;
    const offset = wordSourceOffset(owner, { node: position.startContainer, offset: position.startOffset });
    if (!allowSource && options.contains(source, { paragraphId, offset })) return;
    return { target: { paragraphId, offset }, rect: position.getBoundingClientRect(), vertical: getComputedStyle(owner).writingMode !== 'horizontal-tb' };
  }

  function clear(): void {
    const pointer = gesture?.start.pointerId;
    gesture = undefined;
    cancelAnimationFrame(frame);
    frame = 0;
    delete root.dataset.wordTextDragging;
    guide.remove();
    if (pointer !== undefined && root.hasPointerCapture(pointer)) root.releasePointerCapture(pointer);
  }
  function update(): void {
    frame = 0;
    if (!gesture?.moved) return;
    const { pointer: event, source } = gesture;
    const bounds = root.getBoundingClientRect();
    if (event.clientY < bounds.top - 16 || event.clientY > bounds.bottom + 16 || event.clientX < bounds.left || event.clientX > bounds.right) {
      guide.remove();
      return;
    }
    const edge = 28;
    const delta = Math.min(0, event.clientY - bounds.top - edge) + Math.max(0, event.clientY - bounds.bottom + edge);
    const previous = root.scrollTop;
    if (delta) root.scrollBy(0, delta / 3);
    const next = location(event, source);
    const effect = copies(event) ? 'copy' : 'move';
    root.dataset.wordTextDragging = next ? effect : 'invalid';
    if (next) {
      const { rect, vertical } = next;
      Object.assign(guide.style, { left: rect.left + 'px', top: rect.top + 'px',
        width: (vertical ? Math.max(2, rect.width) : 2) + 'px',
        height: (vertical ? 2 : Math.max(2, rect.height)) + 'px' });
      guide.dataset.wordDropEffect = effect;
      if (!guide.isConnected) root.append(guide);
    } else guide.remove();
    if (root.scrollTop !== previous) frame = requestAnimationFrame(update);
  }

  root.addEventListener('pointerdown', event => {
    pressed = undefined;
    if (event.button !== 0 || event.pointerType !== 'mouse' || event.shiftKey || !(event.target instanceof Element)
      || event.target.closest('img,button,input,select,[data-word-picture],[data-word-graphic]')) return;
    const selection = root.ownerDocument.getSelection();
    if (!selection || selection.isCollapsed || !selection.rangeCount || !root.contains(selection.anchorNode)) return;
    if (![...selection.getRangeAt(0).getClientRects()].some(rect =>
      rect.left + .25 < event.clientX && event.clientX < rect.right - .25
      && rect.top <= event.clientY && event.clientY <= rect.bottom)) return;
    pressed = event;
  }, { signal, capture: true });
  root.addEventListener('mousedown', event => {
    const start = pressed;
    pressed = undefined;
    if (!start || event.detail !== 1) return;
    const source = options.start();
    if (!source) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    gesture = { source, start, pointer: start, moved: false };
  }, { signal, capture: true });
  view.addEventListener('pointermove', event => {
    if (!gesture || event.pointerId !== gesture.start.pointerId) return;
    if (!gesture.moved) {
      if (Math.hypot(event.clientX - gesture.start.clientX, event.clientY - gesture.start.clientY) < 4) return;
      gesture.moved = true;
      root.setPointerCapture(event.pointerId);
    }
    event.preventDefault();
    event.stopPropagation();
    gesture.pointer = event;
    if (!frame) frame = requestAnimationFrame(update);
  }, { signal, capture: true });
  view.addEventListener('pointerup', event => {
    if (!gesture || event.pointerId !== gesture.start.pointerId) return;
    event.stopPropagation();
    const { source, moved } = gesture;
    const next = location(event, source, !moved);
    clear();
    if (!next) return;
    if (moved) options.drop(source, next.target, copies(event));
    else options.collapse(next.target);
  }, { signal, capture: true });
  view.addEventListener('keydown', event => {
    if (!gesture || event.isComposing || event.key !== 'Escape') return;
    event.preventDefault();
    event.stopPropagation();
    clear();
  }, { signal, capture: true });
  view.addEventListener('blur', clear, { signal });
  root.addEventListener('lostpointercapture', clear, { signal });
  root.addEventListener('pointercancel', clear, { signal });
  signal.addEventListener('abort', clear, { once: true });
}
