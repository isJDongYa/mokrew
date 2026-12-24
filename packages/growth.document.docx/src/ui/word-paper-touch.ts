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
import { wordPaperPoint, type WordPaperRange } from './word-paper-input.js';
import type { Caption } from '@mokrew/workbench/ui/values';

type Point = { clientX: number; clientY: number };

export function mountWordPaperTouch(root: HTMLElement, signal: AbortSignal, options: {
  text: (paragraphId: string) => string | undefined;
  select: (range: WordPaperRange) => boolean;
  menu: (point: Point, target: Element) => void;
  label: (title: Caption) => string;
}) {
  const doc = root.ownerDocument;
  const layer = element('span', 'word-touch-selection');
  layer.contentEditable = 'false';
  const markers = {
    start: button(options.label(['拖动选区起点', 'Drag selection start']), () => {}, undefined, 'word-touch-selection-handle'),
    end: button(options.label(['拖动选区终点', 'Drag selection end']), () => {}, undefined, 'word-touch-selection-handle'),
  };
  for (const [end, handle] of Object.entries(markers)) { handle.dataset.wordTouchHandle = end; handle.textContent = ''; layer.append(handle) }
  let hold: { id: number; point: Point; target: Element; timer: number; selected: boolean } | undefined;
  let drag: { id: number; handle: HTMLElement; fixed: { node: Node; offset: number } } | undefined;
  let active = false;
  let suppressClick = false;
  let frame = 0;
  const stopHold = () => {
    if (hold) window.clearTimeout(hold.timer);
    hold = undefined;
  };
  const clear = () => {
    active = false;
    cancelAnimationFrame(frame);
    frame = 0;
    layer.remove();
  };
  const paint = () => {
    frame = 0;
    if (!active) return;
    const selection = doc.getSelection();
    if (!selection?.rangeCount || selection.isCollapsed) { if (!drag) clear(); return }
    const range = selection.getRangeAt(0);
    if (!root.contains(range.commonAncestorContainer)) { clear(); return }
    const viewport = root.getBoundingClientRect();
    for (const end of ['start', 'end'] as const) {
      const current = range.cloneRange();
      current.collapse(end === 'start');
      const bounds = current.getClientRects()[0];
      const handle = markers[end];
      handle.hidden = !bounds || bounds.bottom < viewport.top || bounds.bottom > viewport.bottom
        || bounds.left < viewport.left || bounds.left > viewport.right;
      if (bounds) { handle.style.left = bounds.left + 'px'; handle.style.top = bounds.bottom + 'px' }
    }
  };
  const repaint = () => { if (active && !frame) frame = requestAnimationFrame(paint) };
  const caret = (point: Point) => {
    const node = doc.caretRangeFromPoint(point.clientX, point.clientY);
    return node && wordPaperPoint(root, node.startContainer, node.startOffset) ? node : undefined;
  };
  function release(): void {
    const current = drag;
    drag = undefined;
    if (current?.handle.hasPointerCapture(current.id)) current.handle.releasePointerCapture(current.id);
  }
  root.addEventListener('pointerdown', event => {
    if (event.pointerType !== 'touch') {
      stopHold();
      if (!drag) clear();
      return;
    }
    if (!event.isPrimary) { stopHold(); return }
    if (!(event.target instanceof Element)) return;
    const handle = event.target.closest<HTMLElement>('[data-word-touch-handle]');
    if (handle && active) {
      const selection = doc.getSelection();
      const range = selection?.rangeCount && selection.getRangeAt(0);
      if (!range) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      const end = handle.dataset.wordTouchHandle === 'start' ? 'start' : 'end';
      const fixed = end === 'start' ? { node: range.endContainer, offset: range.endOffset } : { node: range.startContainer, offset: range.startOffset };
      drag = { id: event.pointerId, handle, fixed };
      handle.setPointerCapture(event.pointerId);
      return;
    }
    stopHold();
    clear();
    suppressClick = false;
    const target = event.target;
    if (!target.closest('[data-word-paper-text]') || target.closest('button,input,select,[data-word-graphic],[data-word-picture]')) return;
    const point = { clientX: event.clientX, clientY: event.clientY };
    hold = { id: event.pointerId, point, target, selected: false, timer: window.setTimeout(() => {
      const range = caret(point);
      const from = range && wordPaperPoint(root, range.startContainer, range.startOffset);
      const value = from && options.text(from.paragraphId);
      if (!hold || !from || !value) return;
      const word = new Intl.Segmenter(undefined, { granularity: 'word' }).segment(value).containing(Math.min(from.offset, value.length - 1));
      if (!word?.segment.trim()) return;
      const first = { ...from, offset: word.index }, last = { ...from, offset: word.index + word.segment.length };
      if (!options.select({ start: first, end: last })) return;
      hold.selected = suppressClick = active = true;
      root.append(layer);
      paint();
    }, 480) };
  }, { signal, capture: true });
  window.addEventListener('pointermove', event => {
    if (hold?.id === event.pointerId && !hold.selected
      && Math.hypot(hold.point.clientX - event.clientX, hold.point.clientY - event.clientY) > 8) stopHold();
    if (drag?.id !== event.pointerId) return;
    const location = caret(event);
    if (location && root.contains(drag.fixed.node)) {
      const { node, offset } = drag.fixed;
      doc.getSelection()?.setBaseAndExtent(node, offset, location.startContainer, location.startOffset);
      repaint();
    }
    event.preventDefault();
    event.stopPropagation();
  }, { signal, capture: true });
  window.addEventListener('pointerup', event => {
    if (drag?.id === event.pointerId) {
      suppressClick = true;
      release();
      event.preventDefault();
      event.stopPropagation();
    }
    if (hold?.id !== event.pointerId) return;
    const current = hold;
    stopHold();
    if (current.selected) {
      options.menu(current.point, current.target);
      event.preventDefault();
      event.stopPropagation();
    }
  }, { signal, capture: true });
  for (const handle of Object.values(markers)) handle.addEventListener('lostpointercapture', release, { signal });
  root.addEventListener('click', event => {
    if (!suppressClick || !(event instanceof PointerEvent) || event.pointerType !== 'touch') return;
    suppressClick = false;
    event.preventDefault();
    event.stopImmediatePropagation();
  }, { signal, capture: true });
  root.addEventListener('contextmenu', event => {
    if (!hold?.selected) return;
    event.preventDefault();
    event.stopImmediatePropagation();
  }, { signal, capture: true });
  window.addEventListener('pointercancel', event => {
    if (hold?.id === event.pointerId) stopHold();
    if (drag?.id === event.pointerId) release();
  }, { signal });
  window.addEventListener('blur', () => { stopHold(); release(); clear() }, { signal });
  root.addEventListener('scroll', repaint, { signal, passive: true });
  doc.addEventListener('selectionchange', repaint, { signal });
  signal.addEventListener('abort', () => { stopHold(); release(); clear() }, { once: true });
}
