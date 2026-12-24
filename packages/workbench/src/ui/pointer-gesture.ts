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
export const pointerSurfaceDeactivated = 'pointer-surface-deactivated';

export function previewFrame(signal: AbortSignal) {
  let frame: number | undefined;
  let paint: (() => void) | undefined;
  function cancel(): void {
    if (frame !== undefined) cancelAnimationFrame(frame);
    frame = undefined;
    paint = undefined;
  }
  signal.addEventListener('abort', cancel, { once: true });
  return {
    schedule(next: () => void): void {
      if (signal.aborted) return;
      paint = next;
      if (frame !== undefined) return;
      frame = requestAnimationFrame(() => {
        const pending = paint;
        frame = undefined;
        paint = undefined;
        if (!signal.aborted) pending?.();
      });
    },
    cancel,
  };
}

export type PointerPreview = (paint: () => void) => void;

export function trackPointer(start: PointerEvent, signal: AbortSignal, move: (event: PointerEvent, preview: PointerPreview) => void,
  finish: (event: PointerEvent | undefined) => void, escape?: () => void,
  modifierChange?: (event: KeyboardEvent, preview: PointerPreview) => void): (() => void) | undefined {
  if (signal.aborted) return;
  const controller = new AbortController();
  const options = { capture: true, signal: controller.signal };
  const preview = previewFrame(controller.signal);
  const target = start.currentTarget instanceof Element ? start.currentTarget : undefined;
  const owner = start.view ?? target?.ownerDocument.defaultView ?? window;
  function stop(event?: PointerEvent): void {
    if (controller.signal.aborted) return;
    controller.abort();
    finish(event);
  }
  owner.addEventListener('pointermove', event => {
    if (event.pointerId === start.pointerId && event.buttons & 1) move(event, preview.schedule);
  }, options);
  owner.addEventListener('pointerup', event => {
    if (event.pointerId === start.pointerId) stop(event);
  }, options);
  owner.addEventListener('pointercancel', event => {
    if (event.pointerId === start.pointerId) stop();
  }, options);
  owner.addEventListener('lostpointercapture', event => {
    if (event.pointerId === start.pointerId) stop();
  }, options);
  owner.addEventListener('blur', () => stop(), { signal: controller.signal });
  owner.addEventListener('keydown', event => {
    if (event.key !== 'Escape') { modifierChange?.(event, preview.schedule); return }
    event.preventDefault();
    event.stopImmediatePropagation();
    stop();
    escape?.();
  }, options);
  if (modifierChange) owner.addEventListener('keyup', event => modifierChange(event, preview.schedule), options);
  const surface = target?.closest('[data-pointer-surface]') ?? target?.querySelector(':scope > [data-pointer-surface]');
  surface?.addEventListener(pointerSurfaceDeactivated, () => stop(), { once: true, signal: controller.signal });
  signal.addEventListener('abort', () => stop(), { once: true, signal: controller.signal });
  return stop;
}
