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
import { numeric } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const emuPerInch = 914400;

export function mountSlideRulers(app: Workbench, horizontal: HTMLElement, center: HTMLElement, viewport: HTMLElement,
  getSurface: () => HTMLElement | undefined, dimensions: Fields, selection: () => readonly string[], signal: AbortSignal): () => void {
  const vertical = element('div', 'office-slide-ruler office-slide-ruler-y');
  const top = element('div', 'office-slide-ruler office-slide-ruler-x');
  top.setAttribute('aria-label', officeLabel(app, ['水平标尺（厘米）', 'Horizontal ruler (cm)']));
  vertical.setAttribute('aria-label', officeLabel(app, ['垂直标尺（厘米）', 'Vertical ruler (cm)']));
  horizontal.append(top);
  center.append(vertical);
  let frame = 0;
  let observed: HTMLElement | undefined;
  const observer = new ResizeObserver(schedule);
  observer.observe(viewport);
  observer.observe(horizontal);
  viewport.addEventListener('scroll', schedule, { signal, passive: true });
  signal.addEventListener('abort', () => {
    cancelAnimationFrame(frame);
    observer.disconnect();
    top.remove();
    vertical.remove();
  }, { once: true });
  schedule();
  return schedule;

  function schedule() {
    if (!frame && !signal.aborted) frame = requestAnimationFrame(update);
  }
  function update() {
    frame = 0;
    const surface = getSurface();
    const active = !horizontal.hidden && surface && !surface.hidden;
    top.hidden = vertical.hidden = !active;
    if (!surface || !active) return;
    if (surface !== observed) {
      if (observed) observer.unobserve(observed);
      observer.observe(surface);
      observed = surface;
    }
    const slide = surface.getBoundingClientRect();
    const view = viewport.getBoundingClientRect();
    const header = horizontal.getBoundingClientRect();
    const centerBox = center.getBoundingClientRect();
    top.style.left = view.left - header.left + 'px';
    top.style.width = view.width + 'px';
    vertical.style.top = view.top - centerBox.top + 'px';
    vertical.style.left = Math.max(0, slide.left - centerBox.left - 17) + 'px';
    vertical.style.height = view.height + 'px';
    const selected = new Set(selection());
    const objects = [...surface.querySelectorAll<HTMLElement>('[data-slide-shape]')]
      .filter(node => selected.has(node.dataset.slideShape ?? ''))
      .map(node => node.getBoundingClientRect());
    draw(top, slide.left - view.left, slide.width, numeric(dimensions.width), view.width, objects.map(box => [box.left - view.left, box.right - view.left]));
    draw(vertical, slide.top - view.top, slide.height, numeric(dimensions.height), view.height, objects.map(box => [box.top - view.top, box.bottom - view.top]));
  }
}

function draw(track: HTMLElement, origin: number, length: number, nativeLength: number, visible: number, markers: number[][]) {
  const range = nativeLength / emuPerInch;
  const scale = length / range;
  const position = track.classList.contains('office-slide-ruler-x') ? 'left' : 'top';
  const fragment = document.createDocumentFragment();
  if (range > 0 && scale > 0) {
    const pixelsPerCm = scale / 2.54;
    const major = pixelsPerCm >= 80 ? .5 : pixelsPerCm >= 39 ? 1 : 2 * Math.ceil(19 / pixelsPerCm);
    const divisions = pixelsPerCm * major >= 40 ? 8 : 4;
    const minor = major / divisions;
    const center = origin + length / 2;
    const first = Math.ceil((Math.max(0, origin) - center) / (minor * pixelsPerCm));
    const last = Math.floor((Math.min(visible, origin + length) - center) / (minor * pixelsPerCm));
    const mark = (pixel: number, cm?: number) => {
      const tick = element('span', 'office-slide-ruler-tick', cm === undefined ? undefined : String(Math.abs(cm)));
      tick.style[position] = pixel + 'px';
      if (cm !== undefined || pixel === origin) tick.dataset.rulerInches = String((pixel - origin) / scale);
      if (cm !== undefined) tick.dataset.rulerCentimeters = String(cm);
      fragment.append(tick);
    };
    if (origin >= 0 && origin <= visible && Math.abs(center + first * minor * pixelsPerCm - origin) > .1) mark(origin);
    for (let i = first; i <= last; i++) {
      const cm = i * minor;
      mark(center + cm * pixelsPerCm, i % divisions ? undefined : cm);
    }
    for (const coordinate of new Set(markers.flat().filter(value => value >= 0 && value <= visible))) {
      const marker = element('span', 'office-slide-ruler-object');
      marker.style[position] = coordinate + 'px';
      marker.dataset.rulerObjectInches = String(Number(((coordinate - origin) / scale).toFixed(3)));
      marker.title = marker.dataset.rulerObjectInches + ' in';
      fragment.append(marker);
    }
  }
  track.replaceChildren(fragment);
}
