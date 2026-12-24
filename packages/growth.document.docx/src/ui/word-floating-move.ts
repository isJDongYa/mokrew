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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { element } from '@mokrew/workbench/ui/elements';
import { scrollWordPaperEdge } from './word-paper-edge-scroll.js';
import { wordFloatingOffset, wordFloatingPlacement, type WordFloatingPlacement } from './word/render/word-floating-layout.js';
import { wordFloatingWrapPreview } from './word-floating-wrap-preview.js';

export function wordFloatingPositionCommand(frame: HTMLElement, placement: WordFloatingPlacement, position: { x?: number; y?: number }): WordCommand<'word.updateDrawing' | 'word.setImageProperties'> {
  const reference = placement.anchor.simple ? 'page' : undefined;
  const kind = frame.hasAttribute('data-word-vml-move') ? 'word.updateDrawing' : 'word.setImageProperties';
  return { kind, drawingId: placement.id,
    ...(position.x !== undefined || reference ? { horizontalOffset: wordFloatingOffset(placement, 'x', position.x ?? placement.x, reference) } : {}),
    ...(position.y !== undefined || reference ? { verticalOffset: wordFloatingOffset(placement, 'y', position.y ?? placement.y, reference) } : {}),
    ...(reference ? { horizontalRelativeFrom: reference, verticalRelativeFrom: reference } : {}) };
}

export function mountWordFloatingMove(root: HTMLElement, signal: AbortSignal, options: {
  revision: () => number | undefined;
  snap:(placement:WordFloatingPlacement,x:number,y:number)=>{x:number;y:number}|undefined;
  select: (frame: HTMLElement) => void;
  enabled: () => boolean;
  commit: (command: WordCommand<'word.updateDrawing' | 'word.setImageProperties'>) => void;
}) {
  const doc = root.ownerDocument;
  const view = doc.defaultView ?? window;
  const offset = (value: number) => `${Math.round(value * 10) / 10} pt`;
  root.addEventListener('pointerdown', event => {
    if (event.button !== 0 || event.metaKey || event.ctrlKey || event.shiftKey || !options.enabled() || !(event.target instanceof Element)
      || event.target.closest('button,input,textarea,[data-word-anchor-target]')) return;
    const object = event.target.closest<HTMLElement>('[data-word-floating-anchor]:is([data-word-picture],[data-word-native-shape],[data-word-text-box],[data-word-vml-move])');
    const page = object?.closest<HTMLElement>('.office-page');
    const original = object && wordFloatingPlacement(object);
    const drawingId = object?.dataset.wordPicture ?? object?.dataset.wordNativeShape ?? object?.dataset.wordTextBox ?? object?.dataset.wordVmlShape;
    const revision = options.revision();
    if (!object || !page || !original || !drawingId || revision === undefined) return;
    const legacy = object.hasAttribute('data-word-vml-move');
    if (legacy) {
      event.preventDefault();
      object.focus({preventScroll:true});
    }
    if (object.hasAttribute('data-word-text-box')) {
      const bounds = object.getBoundingClientRect();
      const x = event.clientX, y = event.clientY;
      if (event.target.closest('.word-text-box-story')
        || Math.min(x - bounds.left, bounds.right - x, y - bounds.top, bounds.bottom - y) > 6) return;
      // A drag starting on the frame must not also extend the native
      // selection through the editable story while the ghost is moving.
      event.preventDefault();
    }
    const start = { x: event.clientX, y: event.clientY, pointer: event.pointerId };
    const geometry = page.getBoundingClientRect();
    const scale = geometry.width / page.offsetWidth;
    if (!(scale > 0)) return;
    const moveEvents = new AbortController();
    const active = moveEvents.signal;
    const wrapping = wordFloatingWrapPreview();
    const preview = element('div', 'word-floating-drag');
    const ghost = element('div', 'word-floating-drag-ghost');
    const horizontal = element('span', 'word-floating-drag-horizontal');
    const vertical = element('span', 'word-floating-drag-vertical');
    const dimensions = element('span', 'word-table-resize-value');
    preview.setAttribute('aria-hidden', 'true');
    preview.append(horizontal, vertical, ghost, dimensions);
    let moving = false;
    let frame = 0;
    let latest = event;
    let proposed: { x: number; y: number } | undefined;
    const current = () => object.isConnected && options.enabled() && revision === options.revision();
    const clear = () => {
      moveEvents.abort();
      view.cancelAnimationFrame(frame);
      frame = 0;
      preview.remove();
      wrapping.clear();
      delete root.dataset.wordFloatingMoving;
      if (object.hasPointerCapture(start.pointer)) object.releasePointerCapture(start.pointer);
    };
    const schedule = () => {
      if (!frame && !active.aborted) frame = view.requestAnimationFrame(() => {
        frame = 0;
        paint(true);
      });
    };
    const paint = (autoScroll: boolean) => {
      if (!current()) { clear(); return }
      const x = latest.clientX, y = latest.clientY;
      const viewport = root.getBoundingClientRect();
      if (autoScroll && x >= viewport.left - 16 && x <= viewport.right + 16
        && y >= viewport.top - 16 && y <= viewport.bottom + 16 && scrollWordPaperEdge(root, latest)) schedule();
      const bounds = page.getBoundingClientRect();
      const inPage = x >= bounds.left && x <= bounds.right && y >= bounds.top && y <= bounds.bottom;
      root.dataset.wordFloatingMoving = inPage ? 'move' : 'invalid';
      preview.hidden = !inPage;
      if (!inPage) { proposed = undefined; wrapping.clear(); return }
      const maximumX = Math.max(0, page.offsetWidth - original.width);
      const maximumY = Math.max(0, page.offsetHeight - original.height);
      const rawX=original.x+(x-start.x+geometry.left-bounds.left)/scale;
      const rawY=original.y+(y-start.y+geometry.top-bounds.top)/scale;
      const snapped=options.snap(original,rawX,rawY);
      const left=Math.min(maximumX,Math.max(0,snapped?.x??rawX));
      const top=Math.min(maximumY,Math.max(0,snapped?.y??rawY));
      preview.toggleAttribute('data-word-snapped',!!snapped);
      proposed = { x: left, y: top };
      if (autoScroll) wrapping.paint(object, proposed);
      const ghostLeft = bounds.left + left * scale, ghostTop = bounds.top + top * scale;
      Object.assign(ghost.style, { left: ghostLeft + 'px', top: ghostTop + 'px', width: original.width * scale + 'px',
        height: original.height * scale + 'px', transform: 'rotate(' + original.rotation + 'rad)' });
      Object.assign(horizontal.style, { left: bounds.left + 'px', top: ghostTop + 'px', width: bounds.width + 'px' });
      Object.assign(vertical.style, { left: ghostLeft + 'px', top: bounds.top + 'px', height: bounds.height + 'px' });
      const note = Math.min(ghostLeft + 8, root.getBoundingClientRect().right - 132);
      Object.assign(dimensions.style, { left: note + 'px', top: Math.max(bounds.top, ghostTop - 27) + 'px' });
      dimensions.textContent = offset(left * .75) + ' × ' + offset(top * .75);
    };
    signal.addEventListener('abort', clear, { once: true, signal: active });
    view.addEventListener('pointermove', next => {
      if (next.pointerId !== start.pointer) return;
      if (!moving) {
        if (Math.hypot(next.clientX - start.x, next.clientY - start.y) < 4) return;
        moving = true;
        object.setPointerCapture(start.pointer);
        if (!legacy) options.select(object);
        root.append(preview);
      }
      next.preventDefault();
      next.stopPropagation();
      latest = next;
      schedule();
    }, { signal: active, capture: true });
    root.addEventListener('scroll', () => { if (moving) schedule() }, { signal: active });
    view.addEventListener('pointerup', end => {
      if (end.pointerId !== start.pointer) return;
      if (!moving) { clear(); return }
      end.preventDefault();
      end.stopPropagation();
      latest = end;
      paint(false);
      const valid = current();
      clear();
      if (!valid || !proposed || Math.hypot(proposed.x - original.x, proposed.y - original.y) < .1) return;
      options.commit(wordFloatingPositionCommand(object, original, proposed));
    }, { signal: active, capture: true });
    object.addEventListener('lostpointercapture', clear, { signal: active });
    view.addEventListener('pointercancel', clear, { signal: active });
    view.addEventListener('blur', clear, { signal: active });
    view.addEventListener('keydown', key => {
      if (key.key !== 'Escape' || key.isComposing || !moving) return;
      key.preventDefault();
      key.stopImmediatePropagation();
      clear();
    }, { signal: active, capture: true });
  }, { signal, capture: true });
}
