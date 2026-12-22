import { element } from '@mokrew/workbench/ui/elements';

export function slideDrawingTransform(degrees: number, axisRatio: number, horizontal = false, vertical = false): string {
  if (!degrees && !horizontal && !vertical) return '';
  const flipX = horizontal ? -1 : 1;
  const flipY = vertical ? -1 : 1;
  if (Math.abs(axisRatio - 1) < 1e-8) return 'rotate(' + degrees + 'deg) scale(' + flipX + ',' + flipY + ')';
  const angle = degrees * Math.PI / 180;
  const cos = Math.cos(angle), sin = Math.sin(angle);
  return new DOMMatrix([cos * flipX, sin * flipX / axisRatio, -sin * flipY * axisRatio, cos * flipY, 0, 0]).toString();
}

export function slidePreviewFrame(signal: AbortSignal) {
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

export function slidePointerCoordinates(node: HTMLElement, surface: HTMLElement): DOMMatrix {
  let matrix = new DOMMatrix();
  for (let current: HTMLElement | null = node; current && current !== surface; current = current.parentElement) {
    const transform = getComputedStyle(current).transform;
    if (transform !== 'none') matrix = new DOMMatrix(transform).multiply(matrix);
  }
  const rect = surface.getBoundingClientRect();
  return new DOMMatrix().scale(rect.width / (surface.offsetWidth || rect.width || 1),
    rect.height / (surface.offsetHeight || rect.height || 1)).multiply(matrix).inverse();
}

export function slideEdgeScroll(viewport: HTMLElement, continuousPage?: HTMLElement) {
  // Preview transforms can expand scroll overflow. Bound the gesture to the original workspace.
  const width = viewport.scrollWidth;
  const height = viewport.scrollHeight;
  const originY = viewport.scrollTop;
  const page = continuousPage?.getBoundingClientRect();
  const viewportTop = viewport.getBoundingClientRect().top + viewport.clientTop;
  const pageTop = page && originY + page.top - viewportTop;
  const pageEnd = page && originY + page.bottom - viewportTop;
  const speed = (coordinate: number, start: number, end: number) => {
    const edge = Math.min(42, (end - start) / 3);
    if (edge <= 0) return 0;
    if (coordinate < start + edge) return -Math.ceil(15 * (start + edge - coordinate) / edge);
    if (coordinate > end - edge) return Math.ceil(15 * (coordinate - end + edge) / edge);
    return 0;
  };
  const clampStep = (delta: number, value: number, min: number, max: number) =>
    delta < 0 ? Math.max(delta, Math.min(0, min - value)) : Math.min(delta, Math.max(0, max - value));
  return ({ clientX, clientY }: Pick<PointerEvent, 'clientX' | 'clientY'>): boolean => {
    const frame = viewport.getBoundingClientRect();
    const left = frame.left + viewport.clientLeft;
    const top = frame.top + viewport.clientTop;
    const right = left + viewport.clientWidth;
    const bottom = top + viewport.clientHeight;
    if (clientX < left || clientX > right || clientY < top || clientY > bottom) return false;
    const x = viewport.scrollLeft;
    const y = viewport.scrollTop;
    const minY = pageTop === undefined ? 0 : Math.max(0, Math.min(originY, Math.ceil(pageTop)));
    const maxY = pageEnd === undefined ? height : Math.min(height, Math.max(originY + viewport.clientHeight, Math.floor(pageEnd)));
    const dx = clampStep(speed(clientX, left, right), x, 0, width - viewport.clientWidth);
    const dy = clampStep(speed(clientY, top, bottom), y, minY, maxY - viewport.clientHeight);
    if (dx || dy) viewport.scrollBy({ left: dx, top: dy, behavior: 'instant' });
    return viewport.scrollLeft !== x || viewport.scrollTop !== y;
  };
}

export function slideGestureReadout(surface: HTMLElement) {
  const readout = element('output', 'office-slide-gesture-readout');
  readout.setAttribute('aria-hidden', 'true');
  const document = surface.ownerDocument;
  const viewport = surface.closest('.document-body');
  return {
    show(value: string, pointer: Pick<PointerEvent, 'clientX' | 'clientY'>, limited = false, copy = false) {
      if (readout.textContent !== value) readout.textContent = value;
      readout.toggleAttribute('data-slide-size-limited', limited);
      readout.toggleAttribute('data-slide-copy', copy);
      if (!readout.isConnected) document.body.append(readout);
      const frame = viewport?.getBoundingClientRect();
      const left = Math.max(6, (frame?.left ?? 0) + 6);
      const top = Math.max(6, (frame?.top ?? 0) + 6);
      const right = Math.min(document.documentElement.clientWidth, frame?.right ?? Infinity) - 6;
      const bottom = Math.min(document.documentElement.clientHeight, frame?.bottom ?? Infinity) - 6;
      const maxWidth = Math.max(1, right - left) + 'px';
      if (readout.style.maxInlineSize !== maxWidth) readout.style.maxInlineSize = maxWidth;
      const width = readout.offsetWidth, height = readout.offsetHeight;
      const x = pointer.clientX + 17 + width <= right ? pointer.clientX + 17 : pointer.clientX - 17 - width;
      const y = pointer.clientY + 15 + height <= bottom ? pointer.clientY + 15 : pointer.clientY - 15 - height;
      readout.style.left = Math.max(left, Math.min(right - width, x)) + 'px';
      readout.style.top = Math.max(top, Math.min(bottom - height, y)) + 'px';
    },
    remove() { readout.remove() },
  };
}
