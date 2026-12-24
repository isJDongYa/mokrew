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
import { setOptionalField } from '@mokrew/contracts/field-values';
type PageDrag = {
  pointer: number;
  page: number;
  start: { x: number; y: number };
  at: { x: number; y: number };
  selection: number[];
  running: boolean;
  cancelled: boolean;
  boundary?: number;
};

export function enablePdfPageReorder(list: HTMLElement, scroll: HTMLElement, signal: AbortSignal, options: {
  active: () => boolean;
  select: (page: number) => number[];
  label: (count: number) => string;
  unavailable: string;
  move: (selection: number[], boundary: number) => void;
}): () => void {
  let drag: PageDrag | undefined;
  let frame: number | undefined;
  let line: HTMLElement | undefined;
  const blocked = document.createElement('div');
  blocked.className = 'pdf-page-drop-blocked';
  blocked.setAttribute('role', 'status');
  blocked.textContent = options.unavailable;
  let suppressClick = false;
  const rows = () => Array.from(list.querySelectorAll<HTMLElement>('[data-office-pdf-page]'));

  function clearLine(): void {
    blocked.remove();
    line?.removeAttribute('data-pdf-drop-edge');
    line?.removeAttribute('data-pdf-drop-label');
    line = undefined;
  }
  function stop(): PageDrag | undefined {
    const previous = drag;
    drag = undefined;
    if (frame !== undefined) cancelAnimationFrame(frame);
    frame = undefined;
    clearLine();
    list.removeAttribute('data-pdf-reordering');
    if (previous && list.hasPointerCapture(previous.pointer)) list.releasePointerCapture(previous.pointer);
    return previous;
  }
  function paint(gesture: PageDrag, autoScroll: boolean): void {
    const bounds = scroll.getBoundingClientRect();
    const near = gesture.at.x >= bounds.left - 20 && gesture.at.x <= bounds.right + 20;
    const edge = 38;
    const speed = !near ? 0 : gesture.at.y < bounds.top + edge ? -Math.min(14, (bounds.top + edge - gesture.at.y) / 3)
      : gesture.at.y > bounds.bottom - edge ? Math.min(14, (gesture.at.y - bounds.bottom + edge) / 3) : 0;
    if (autoScroll && speed) scroll.scrollTop += speed;
    const tiles = rows();
    const y = Math.max(bounds.top, Math.min(bounds.bottom, gesture.at.y));
    const grid=Boolean(list.closest('[data-pdf-grid]'));
    const index = tiles.findIndex(row => {
      const rect = row.getBoundingClientRect();
      if(grid) return y<rect.top-8 || y<=rect.bottom+8 && gesture.at.x<(rect.left+rect.right)/2;
      return y < (rect.top + rect.bottom)/2;
    });
    let next = near ? (index < 0 ? tiles.at(-1) : tiles[index]) : undefined;
    setOptionalField(gesture, 'boundary', next ? Number(next.dataset.officePdfPage) + (index < 0 ? 1 : 0) : undefined);
    if (gesture.boundary !== undefined) {
      const selected = gesture.selection;
      const first = selected[0];
      if (first !== undefined && first <= gesture.boundary && gesture.boundary <= first + selected.length &&
        selected.every((page,index) => page === first + index)) {
        delete gesture.boundary;
        next = undefined;
      }
    }
    if (next !== line) clearLine();
    if (next) {
      line = next;
      line.dataset.pdfDropEdge = index < 0 ? 'after' : 'before';
      line.dataset.pdfDropLabel = options.label(gesture.selection.length);
    } else {
      if (!blocked.isConnected) document.body.append(blocked);
      blocked.style.left = Math.max(4, Math.min(innerWidth - blocked.offsetWidth - 4, gesture.at.x + 12)) + 'px';
      blocked.style.top = Math.max(4, Math.min(innerHeight - blocked.offsetHeight - 4, gesture.at.y - blocked.offsetHeight - 12)) + 'px';
    }
    if (autoScroll && (speed < 0 && scroll.scrollTop > 0 || speed > 0 && Math.ceil(scroll.scrollTop) < scroll.scrollHeight-scroll.clientHeight)) requestPaint();
  }
  function requestPaint(): void {
    frame ??= requestAnimationFrame(() => {
      frame = undefined;
      if (drag?.running && !drag.cancelled && options.active()) paint(drag, true);
    });
  }
  list.addEventListener('pointerdown', event => {
    suppressClick = false;
    if (drag || !options.active() || event.button !== 0 || !(event.target instanceof Element)) return;
    const row = event.target.closest<HTMLElement>('[data-office-pdf-page]');
    if (!row || event.ctrlKey || event.metaKey || event.shiftKey) return;
    const point = { x: event.clientX, y: event.clientY };
    drag = { pointer: event.pointerId, page: Number(row.dataset.officePdfPage), start: point, at: point,
      selection: [], running: false, cancelled: false };
  }, { signal });
  document.addEventListener('pointermove', event => {
    const gesture = drag;
    if (!gesture || gesture.pointer !== event.pointerId || gesture.cancelled) return;
    if (!options.active()) { stop(); return }
    const at = { x: event.clientX, y: event.clientY };
    if (!gesture.running) {
      if (Math.hypot(at.x - gesture.start.x, at.y - gesture.start.y) < 4) return;
      gesture.selection = options.select(gesture.page);
      suppressClick = gesture.running = true;
      list.setAttribute('data-pdf-reordering', '');
      window.getSelection()?.removeAllRanges();
      try { list.setPointerCapture(event.pointerId) } catch { /* Synthetic pointers cannot be captured. */ }
    }
    event.preventDefault();
    gesture.at = at;
    requestPaint();
  }, { capture:true, signal });
  document.addEventListener('pointerup', event => {
    const gesture = drag;
    if (!gesture || gesture.pointer !== event.pointerId) return;
    if (gesture.running) event.preventDefault();
    if (gesture.running && !gesture.cancelled && options.active() && (gesture.boundary===undefined
      || gesture.at.x!==event.clientX || gesture.at.y!==event.clientY)) {
      gesture.at = { x: event.clientX, y: event.clientY };
      paint(gesture, false);
    }
    stop();
    if (gesture.running && !gesture.cancelled && gesture.boundary !== undefined && options.active()) {
      options.move(gesture.selection, gesture.boundary);
    }
  }, { capture:true, signal });
  list.addEventListener('click', event => {
    if (!suppressClick || !event.detail) return;
    suppressClick = false;
    event.preventDefault();
    event.stopImmediatePropagation();
  }, { capture:true, signal });
  list.addEventListener('dragstart', event => { if (options.active()) event.preventDefault() }, { signal });
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || !drag?.running) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    drag.cancelled = true;
    clearLine();
    list.removeAttribute('data-pdf-reordering');
  }, { capture:true, signal });
  document.addEventListener('pointercancel', event => { if (drag?.pointer === event.pointerId) stop() }, { signal });
  list.addEventListener('lostpointercapture', event => {
    if (event.target===list && drag?.pointer===event.pointerId && !list.hasPointerCapture(event.pointerId)) stop();
  }, { signal });
  window.addEventListener('blur', stop, { signal });
  signal.addEventListener('abort', stop, { once:true });
  return () => { stop() };
}
