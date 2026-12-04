import { element } from './dom.js';
import { numeric, officeLabel } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

const emuPerInch = 914400;

export function mountSlideRulers(app: Workbench, horizontal: HTMLElement, center: HTMLElement, viewport: HTMLElement,
  getSurface: () => HTMLElement | undefined, dimensions: Fields, selection: () => readonly string[], signal: AbortSignal): () => void {
  const vertical = element('div', 'office-slide-ruler office-slide-ruler-y');
  const top = element('div', 'office-slide-ruler office-slide-ruler-x');
  top.setAttribute('aria-label', officeLabel(app, ['水平标尺（英寸）', 'Horizontal ruler (in)']));
  vertical.setAttribute('aria-label', officeLabel(app, ['垂直标尺（英寸）', 'Vertical ruler (in)']));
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
    const major = scale >= 152 ? .5 : scale >= 44 ? 1 : Math.ceil(44 / scale);
    const minor = scale * major >= 64 ? major / 8 : major / 4;
    const start = Math.max(0, Math.ceil(-origin / (minor * scale)));
    const finish = Math.floor(Math.min(range, (visible - origin) / scale) / minor);
    for (let index = start; index <= finish; index++) {
      const inches = index * minor;
      const coordinate = origin + inches * scale;
      const isMajor = Math.abs(inches / major - Math.round(inches / major)) < .0001;
      const tick = element('span', 'office-slide-ruler-tick', isMajor ? String(inches) : undefined);
      tick.style[position] = coordinate + 'px';
      if (isMajor) tick.dataset.rulerInches = String(inches);
      fragment.append(tick);
    }
    for (const coordinate of new Set(markers.flat().filter(value => value >= 0 && value <= visible).map(Math.round))) {
      const marker = element('span', 'office-slide-ruler-object');
      marker.style[position] = coordinate + 'px';
      marker.dataset.rulerObjectInches = String(Number(((coordinate - origin) / scale).toFixed(3)));
      marker.title = marker.dataset.rulerObjectInches + ' in';
      fragment.append(marker);
    }
  }
  track.replaceChildren(fragment);
}
