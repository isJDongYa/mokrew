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
import { element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type SlideInsertionPoint = {
  position: number;
  sectionId: string | null;
  sectionName?: string;
};

export type SlideDropTarget = SlideInsertionPoint & { marker: HTMLElement; side: 'before' | 'after' };

type Pointer = { x: number; y: number; copy: boolean };
type Drag = {
  source: HTMLElement;
  ids: readonly string[];
  active: string;
  preview: HTMLElement;
  caption: HTMLElement;
  nativePreview: HTMLCanvasElement;
  originalFocus?: HTMLElement;
};

export function mountSlideThumbnailDrag(app: Workbench, pane: HTMLElement, signal: AbortSignal, options: {
  slideIds: readonly string[];
  pickUp: (id: string) => { ids: readonly string[]; active: string };
  targetAt: (x: number, y: number) => SlideDropTarget | undefined;
  drop: (target: SlideInsertionPoint, ids: readonly string[], active: string, copy: boolean) => void;
}) {
  const mac = navigator.platform.startsWith('Mac');
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  let drag: Drag | undefined;
  let pointer: Pointer | undefined;
  let marker: HTMLElement | undefined;
  let frame = 0;

  function inside(x: number, y: number): boolean {
    const box = pane.getBoundingClientRect();
    return x >= box.left && x <= box.right && y >= box.top && y <= box.bottom;
  }

  function clearMarker(): void {
    if (!marker) return;
    delete marker.dataset.slideDrop;
    delete marker.dataset.slideDropEffect;
    marker = undefined;
  }

  function leave(): void {
    pointer = undefined;
    clearMarker();
    if (frame) cancelAnimationFrame(frame);
    frame = 0;
    if (drag) drag.preview.hidden = true;
  }

  function finish(restoreFocus = false): void {
    leave();
    if (!drag) return;
    const { originalFocus } = drag;
    delete drag.source.dataset.slideDragging;
    drag.preview.remove();
    drag.nativePreview.remove();
    drag = undefined;
    if (restoreFocus && originalFocus?.isConnected) originalFocus.focus({ preventScroll: true });
  }

  function paint(): void {
    if (!drag || !pointer) return;
    const { x, y, copy } = pointer;
    const target = options.targetAt(x, y);
    if (marker !== target?.marker) clearMarker();
    if (target) {
      marker = target.marker;
      marker.dataset.slideDrop = target.side;
      marker.dataset.slideDropEffect = copy ? 'copy' : 'move';
    }
    const action = copy ? local('复制', 'Copy') : local('移动', 'Move');
    const ids = drag.ids;
    const count = ids.length;
    const before = target && (copy ? target.position : options.slideIds.slice(0, target.position)
      .filter(id => !ids.includes(id)).length);
    const where = before === undefined ? '' : local(' · 第 ' + (before + 1) + ' 页位置', ' · Position ' + (before + 1));
    const caption = local(action + ' ' + count + ' 页', action + ' ' + count + (count === 1 ? ' slide' : ' slides'))
      + where + (target?.sectionName ? ' · ' + target.sectionName : '');
    if (drag.caption.textContent !== caption) drag.caption.textContent = caption;
    drag.preview.dataset.slideDragEffect = copy ? 'copy' : 'move';
    drag.preview.hidden = false;
    const width = drag.preview.offsetWidth;
    const height = drag.preview.offsetHeight;
    drag.preview.style.left = Math.max(4, Math.min(innerWidth - width - 4, x + 15)) + 'px';
    drag.preview.style.top = Math.max(4, Math.min(innerHeight - height - 4, y + 15)) + 'px';
  }

  function scrollSpeed(): number {
    if (!pointer) return 0;
    const bounds = pane.getBoundingClientRect();
    const title = pane.querySelector('.office-side-title')?.getBoundingClientRect();
    const top = Math.max(title?.bottom ?? bounds.top, bounds.top);
    const edge = Math.min(42, (bounds.bottom - top) / 3);
    if (edge <= 0) return 0;
    if (pointer.y < top + edge) return -Math.ceil(15 * Math.min(1, (top + edge - pointer.y) / edge));
    if (pointer.y > bounds.bottom - edge) return Math.ceil(15 * Math.min(1, (pointer.y - bounds.bottom + edge) / edge));
    return 0;
  }

  function previewFrame(): void {
    frame = 0;
    const speed = scrollSpeed();
    if (speed) pane.scrollBy({ top: speed, behavior: 'instant' });
    paint();
    if (speed && (speed < 0 ? pane.scrollTop > 0 : pane.scrollTop < pane.scrollHeight - pane.clientHeight - 1)) {
      frame = requestAnimationFrame(previewFrame);
    }
  }

  function position(event: DragEvent): Pointer {
    return { x: event.clientX, y: event.clientY, copy: mac ? event.altKey : event.ctrlKey };
  }

  function updateTarget(event: DragEvent): void {
    if (!drag) return;
    event.preventDefault();
    pointer = position(event);
    const target = options.targetAt(pointer.x, pointer.y);
    if (event.dataTransfer) event.dataTransfer.dropEffect = target ? (pointer.copy ? 'copy' : 'move') : 'none';
    if (!frame) frame = requestAnimationFrame(previewFrame);
  }
  pane.addEventListener('dragenter', updateTarget, { signal });
  pane.addEventListener('dragover', updateTarget, { signal });
  pane.addEventListener('dragleave', event => {
    if (drag && !inside(event.clientX, event.clientY)) leave();
  }, { signal });
  pane.addEventListener('drop', event => {
    if (!drag) return;
    event.preventDefault();
    event.stopPropagation();
    const { ids, active } = drag;
    const { x, y, copy } = position(event);
    const target = inside(x, y) ? options.targetAt(x, y) : undefined;
    finish(true);
    if (target) options.drop(target, ids, active, copy);
  }, { signal });
  signal.addEventListener('abort', () => finish(), { once: true });

  return (row: HTMLElement, id: string, label: string, thumbnail: HTMLElement) => {
    let originalFocus: HTMLElement | undefined;
    row.draggable = true;
    row.title = mac ? local('拖动移动，按住 Option 拖动复制', 'Drag to move. Hold Option to copy.')
      : local('拖动移动，按住 Ctrl 拖动复制', 'Drag to move. Hold Ctrl to copy.');
    row.addEventListener('pointerdown', event => {
      const focused = row.ownerDocument.activeElement;
      if (event.button === 0) originalFocus = focused instanceof HTMLElement && focused !== row.ownerDocument.body ? focused : undefined;
    }, { signal, capture: true });
    row.addEventListener('dragstart', event => {
      if (!event.dataTransfer) return;
      const { ids, active } = options.pickUp(id);
      if (!ids.length) { event.preventDefault(); return }
      finish();
      const preview = element('div', 'office-slide-drag-preview');
      preview.dataset.slideDragCount = String(ids.length);
      preview.setAttribute('aria-hidden', 'true');
      preview.inert = true;
      const picture = thumbnail.ownerDocument.importNode(thumbnail, true);
      picture.removeAttribute('id');
      for (const node of picture.querySelectorAll('[id]')) node.removeAttribute('id');
      const count = element('span', 'office-slide-drag-count', String(ids.length));
      const caption = element('span', 'office-slide-drag-caption');
      const nativePreview = element('canvas', 'office-slide-drag-native-preview');
      nativePreview.width = nativePreview.height = 1;
      nativePreview.setAttribute('aria-hidden', 'true');
      preview.append(picture, count, caption);
      (pane.closest('dialog') ?? row.ownerDocument.body).append(nativePreview, preview);
      row.dataset.slideDragging = '';
      drag = { source: row, ids, active, preview, caption, nativePreview, ...optionalField('originalFocus', originalFocus) };
      pointer = position(event);
      paint();
      event.dataTransfer.effectAllowed = 'copyMove';
      event.dataTransfer.setData('application/x-mokrew-pptx-slide', label);
      event.dataTransfer.setDragImage(nativePreview, 0, 0);
    }, { signal });
    row.addEventListener('dragend', () => finish(true), { signal });
  };
}
