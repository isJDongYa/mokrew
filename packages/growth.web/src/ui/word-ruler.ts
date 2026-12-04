import { button, element } from './dom.js';

export type WordIndent = { value: number; base: number; direction: 'ltr' | 'rtl'; commit: (points: number) => void };

export function wordRulers(ruler: HTMLElement, center: HTMLElement, viewport: HTMLElement, page: () => HTMLElement | undefined,
  indent: () => WordIndent | undefined, labels: { horizontal: string; vertical: string; indent: string },
  signal: AbortSignal) {
  const horizontal = element('div', 'word-ruler word-ruler-x');
  const vertical = element('div', 'word-ruler word-ruler-y');
  const xTicks = element('div', 'word-ruler-ticks');
  const yTicks = element('div', 'word-ruler-ticks');
  const handle = button(labels.indent, () => {}, undefined, 'word-indent-handle');
  handle.textContent = '';
  handle.setAttribute('role', 'slider');
  handle.setAttribute('aria-valuemin', '-144');
  handle.setAttribute('aria-valuemax', '360');
  for (const [node, label] of [[horizontal, labels.horizontal], [vertical, labels.vertical]] as const) {
    node.setAttribute('role', 'group');
    node.setAttribute('aria-label', label);
  }
  horizontal.append(xTicks, handle);
  vertical.append(yTicks);
  ruler.append(horizontal);
  center.prepend(vertical);
  const point = 96 / 72;
  let frame = 0;
  let scale = 1;
  let base = 0;
  let drag: { pointer: number; start: number; current: number; target: WordIndent } | undefined;
  let drawnWidth = 0, drawnHeight = 0, previousScale = 0;
  const clamp = (value: number) => Math.min(360, Math.max(-144, Math.round(value * 2) / 2));
  function markers(track: HTMLElement, size: number): void {
    const fragment = document.createDocumentFragment();
    for (let index = 0; index * 12 * scale <= size; index++) {
      const tick = element('span', 'word-ruler-tick', index % 8 ? undefined : String(index / 8));
      tick.style.setProperty('--word-tick-position', index * 12 * scale + 'px');
      tick.dataset.wordTick = index % 8 === 0 ? 'inch' : index % 4 === 0 ? 'half' : 'minor';
      fragment.append(tick);
    }
    track.replaceChildren(fragment);
  }
  function paintHandle(value: number, direction: 'ltr' | 'rtl'): void {
    handle.style.left = base + (direction === 'rtl' ? -1 : 1) * value * point * scale + 'px';
    handle.setAttribute('aria-valuenow', String(value));
    handle.setAttribute('aria-valuetext', value + ' pt');
  }
  function sync(): void {
    frame = 0;
    const sheet = page();
    const visible = !ruler.hidden && Boolean(sheet?.offsetWidth);
    horizontal.hidden = vertical.hidden = !visible;
    if (!sheet || !visible) return;
    const bounds = sheet.getBoundingClientRect();
    const track = ruler.getBoundingClientRect();
    const scroll = viewport.getBoundingClientRect();
    scale = bounds.width / Math.max(1, sheet.offsetWidth);
    horizontal.style.left = bounds.left - track.left + 'px';
    horizontal.style.width = bounds.width + 'px';
    vertical.style.top = bounds.top - scroll.top + 'px';
    vertical.style.height = bounds.height + 'px';
    if (drawnWidth !== bounds.width || drawnHeight !== bounds.height || previousScale !== scale) {
      markers(xTicks, bounds.width);
      markers(yTicks, bounds.height);
      drawnWidth = bounds.width;
      drawnHeight = bounds.height;
      previousScale = scale;
    }
    const target = indent();
    handle.hidden = !target;
    if (target) {
      const margin = getComputedStyle(sheet).getPropertyValue(target.direction === 'rtl' ? '--page-right' : '--page-left');
      const marginOffset = ((parseFloat(margin) || 0) + target.base * point) * scale;
      base = target.direction === 'rtl' ? bounds.width - marginOffset : marginOffset;
      paintHandle(drag?.current ?? target.value, target.direction);
    }
  }
  const update = () => { if (!frame && !signal.aborted) frame = requestAnimationFrame(sync) };
  handle.addEventListener('pointerdown', event => {
    const target = indent();
    if (!target || event.button !== 0) return;
    event.preventDefault();
    handle.focus({ preventScroll: true });
    handle.setPointerCapture(event.pointerId);
    drag = { pointer: event.pointerId, start: event.clientX, current: target.value, target };
  }, { signal });
  handle.addEventListener('pointermove', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    drag.current = clamp(drag.target.value + (event.clientX - drag.start) / (scale * point) * (drag.target.direction === 'rtl' ? -1 : 1));
    paintHandle(drag.current, drag.target.direction);
  }, { signal });
  handle.addEventListener('pointerup', event => {
    if (!drag || event.pointerId !== drag.pointer) return;
    const { current, target } = drag;
    drag = undefined;
    if (current !== target.value) target.commit(current);
  }, { signal });
  handle.addEventListener('pointercancel', () => { drag = undefined; update() }, { signal });
  handle.addEventListener('keydown', event => {
    const target = indent();
    if (!target || !['ArrowLeft', 'ArrowRight'].includes(event.key)) return;
    event.preventDefault();
    const direction = (event.key === 'ArrowRight' ? 1 : -1) * (target.direction === 'rtl' ? -1 : 1);
    target.commit(clamp(target.value + direction * (event.shiftKey ? 6 : 1)));
  }, { signal });
  viewport.addEventListener('scroll', update, { signal, passive: true });
  const observer = new ResizeObserver(update);
  observer.observe(viewport);
  observer.observe(ruler);
  signal.addEventListener('abort', () => {
    observer.disconnect();
    cancelAnimationFrame(frame);
    horizontal.remove();
    vertical.remove();
  }, { once: true });
  update();
  return update;
}
