import { button, element } from './dom.js';
import { numeric, object, officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import { slideShapeBounds, trackPointer } from './slide-canvas-controls.js';
import { slidePointerCoordinates } from './slide-canvas-geometry.js';
import type { Workbench } from './web.js';

const handles = [
  ['left', 'top', ['裁剪左上角', 'Crop top left']], [null, 'top', ['裁剪上边', 'Crop top']],
  ['right', 'top', ['裁剪右上角', 'Crop top right']], ['right', null, ['裁剪右边', 'Crop right']],
  ['right', 'bottom', ['裁剪右下角', 'Crop bottom right']], [null, 'bottom', ['裁剪下边', 'Crop bottom']],
  ['left', 'bottom', ['裁剪左下角', 'Crop bottom left']], ['left', null, ['裁剪左边', 'Crop left']],
] as const;
type Crop = Record<'left' | 'right' | 'top' | 'bottom', number>;

export function startSlidePictureCrop(app: Workbench, node: HTMLElement, surface: HTMLElement, slide: Fields, shape: Fields,
  signal: AbortSignal, commit: (command: Fields) => void): (() => void) | undefined {
  const image = node.querySelector<HTMLImageElement>(':scope > .slide-picture-frame > img');
  const locks = object(shape.locks);
  if (!image || locks.noCrop || locks.noSelect || signal.aborted) return;
  const old = object(shape.crop);
  const initial: Crop = { left: numeric(old.left), top: numeric(old.top), right: numeric(old.right), bottom: numeric(old.bottom) };
  const span = (crop: Crop) => ({ x: 100 - crop.left - crop.right, y: 100 - crop.top - crop.bottom });
  const visible = span(initial);
  const bounds = slideShapeBounds(shape);
  if (visible.x <= 0 || visible.y <= 0 || bounds.width <= 0 || bounds.height <= 0) return;

  const gesture = new AbortController();
  const lifetime = AbortSignal.any([gesture.signal, signal]);
  const local = (caption: Caption) => officeLabel(app, caption);
  const stage = element('div', 'office-slide-crop-stage');
  const frame = element('div', 'office-slide-crop-box');
  const shade = element('div', 'office-slide-crop-shade');
  const source = image.cloneNode() as HTMLImageElement;
  source.alt = '';
  source.draggable = false;
  const observeSource = new MutationObserver(() => {
    const src = image.getAttribute('src');
    if (src) source.src = src;
    else source.removeAttribute('src');
  });
  observeSource.observe(image, { attributes: true, attributeFilter: ['src'] });
  lifetime.addEventListener('abort', () => observeSource.disconnect(), { once: true });
  Object.assign(source.style, { width: '100%', height: '100%', left: '0', top: '0' });
  Object.assign(stage.style, {
    left: -100 * initial.left / visible.x + '%', top: -100 * initial.top / visible.y + '%',
    width: 10000 / visible.x + '%', height: 10000 / visible.y + '%',
  });
  stage.append(source, shade, frame);
  stage.addEventListener('click', event => event.stopPropagation(), { signal: lifetime });
  node.append(stage);
  node.dataset.slideCropping = '';
  let next: Crop = { left: Math.max(0, initial.left), top: Math.max(0, initial.top),
    right: Math.max(0, initial.right), bottom: Math.max(0, initial.bottom) };
  function paint() {
    const { left, top, right, bottom } = next;
    const extent = span(next);
    Object.assign(frame.style, { left: left + '%', top: top + '%', width: extent.x + '%', height: extent.y + '%' });
    const x = 100 - right, y = 100 - bottom;
    shade.style.clipPath = `polygon(evenodd, 0 0, 100% 0, 100% 100%, 0 100%, 0 0, ${left}% ${top}%, ${x}% ${top}%, ${x}% ${y}%, ${left}% ${y}%, ${left}% ${top}%)`;
  }
  for (const [horizontal, vertical, caption] of handles) {
    const handle = element('button', 'office-slide-crop-handle');
    handle.type = 'button';
    handle.setAttribute('aria-label', local(caption));
    handle.dataset.x = horizontal ?? 'center';
    handle.dataset.y = vertical ?? 'center';
    frame.append(handle);
    function adjust(from: Crop, dx: number, dy: number): void {
      function trim(value: number, opposite: number, size: number) {
        return Math.min(100 - opposite - Math.min(size, 1), Math.max(0, value));
      }
      if (horizontal) next[horizontal] = trim(from[horizontal] + (horizontal === 'left' ? dx : -dx),
        from[horizontal === 'left' ? 'right' : 'left'], span(from).x);
      if (vertical) next[vertical] = trim(from[vertical] + (vertical === 'top' ? dy : -dy),
        from[vertical === 'top' ? 'bottom' : 'top'], span(from).y);
      paint();
    }
    handle.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      if (start.isTrusted) handle.setPointerCapture(start.pointerId);
      const from = { ...next };
      const basis = slidePointerCoordinates(node, surface);
      const update = (event: PointerEvent) => {
        const offset = new DOMPoint(event.clientX - start.clientX, event.clientY - start.clientY, 0, 0).matrixTransform(basis);
        adjust(from, offset.x * visible.x / Math.max(1, node.offsetWidth),
          offset.y * visible.y / Math.max(1, node.offsetHeight));
      };
      trackPointer(start, lifetime, update, end => {
        if (end) update(end);
        else { next = from; paint() }
      });
    }, { signal: lifetime });
    handle.addEventListener('keydown', event => {
      const x = Number(event.key === 'ArrowRight') - Number(event.key === 'ArrowLeft');
      const y = Number(event.key === 'ArrowDown') - Number(event.key === 'ArrowUp');
      if (!x && !y) return;
      event.preventDefault();
      event.stopPropagation();
      const step = event.shiftKey ? 5 : .5;
      adjust({ ...next }, x * step, y * step);
    }, { signal: lifetime });
  }
  paint();
  const toolbar = element('div', 'office-slide-quick-tools');
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', local(['图片裁剪操作', 'Picture crop controls']));
  function apply(): void {
    const crop = { left: round(next.left), top: round(next.top), right: round(next.right), bottom: round(next.bottom) };
    close();
    if (Object.keys(crop).every(side => crop[side as keyof Crop] === initial[side as keyof Crop])) return;
    commit({ kind: 'presentation.setImageCrop', slideId: slide.id, shapeId: shape.id, crop, resizeFrame: true });
  }
  const round = (value: number) => Math.round(value * 1000) / 1000;
  const confirm = button(local(['应用裁剪', 'Apply crop']), apply, 'check');
  const cancel = button(local(['取消裁剪', 'Cancel crop']), () => close(), 'x');
  confirm.title = local(['应用裁剪', 'Apply crop']);
  cancel.title = local(['取消裁剪', 'Cancel crop']);
  toolbar.append(confirm, cancel);
  const close = app.popups.toolbar(() => node.isConnected ? frame.getBoundingClientRect() : undefined, toolbar, () => {
    gesture.abort();
    stage.remove();
    delete node.dataset.slideCropping;
  }, node);
  signal.addEventListener('abort', close, { once: true, signal: gesture.signal });
  node.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !(event.target instanceof HTMLButtonElement)) {
      event.preventDefault();
      apply();
    }
  }, { signal: lifetime });
  return close;
}
