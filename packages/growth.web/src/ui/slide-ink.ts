import { element } from './dom.js';
import type { Fields } from './office-ribbon.js';

type Point = { x: number; y: number };
export type SlideStroke = { points: Point[]; color: string; width: number };
export type SlidePointerTool = 'pen' | 'eraser' | 'focus';
const svg = 'http://www.w3.org/2000/svg';
const emuPerPoint = 12700;
const maxPoints = 8192;

export function mountSlideInk(surface: HTMLElement, signal: AbortSignal, options: {
  tool: () => SlidePointerTool | undefined;
  brush: () => Pick<SlideStroke, 'color' | 'width'>;
  commit: (stroke: SlideStroke) => void;
  erase?: (target: EventTarget | null) => void;
}) {
  const layer = document.createElementNS(svg, 'svg');
  layer.classList.add('office-slide-ink-layer');
  layer.setAttribute('viewBox', '0 0 1000 1000');
  layer.setAttribute('preserveAspectRatio', 'none');
  layer.setAttribute('aria-hidden', 'true');
  surface.append(layer);
  const marker = element('div', 'office-slide-focus-marker');
  marker.hidden = true;
  marker.setAttribute('aria-hidden', 'true');
  surface.append(marker);
  const locate = (pointer: PointerEvent) => {
    const rect = surface.getBoundingClientRect();
    const ratio = (value: number, extent: number) => Math.max(0, Math.min(1, value / Math.max(1, extent)));
    return { x: ratio(pointer.clientX - rect.left, rect.width), y: ratio(pointer.clientY - rect.top, rect.height) };
  };
  const createPolyline = ({ points, color, width }: SlideStroke) => {
    const shape = layer.ownerDocument.createElementNS(svg, 'polyline');
    shape.setAttribute('stroke', color);
    shape.setAttribute('stroke-width', String(width * 1.333));
    shape.setAttribute('vector-effect', 'non-scaling-stroke');
    shape.setAttribute('stroke-linecap', 'round');
    shape.setAttribute('stroke-linejoin', 'round');
    shape.setAttribute('fill', 'none');
    updateLine(shape, points);
    return shape;
  };
  surface.addEventListener('pointermove', event => {
    marker.hidden = options.tool() !== 'focus';
    if (marker.hidden) return;
    const p = locate(event);
    marker.style.left = `${p.x * 100}%`;
    marker.style.top = `${p.y * 100}%`;
  }, { signal });
  surface.addEventListener('pointerleave', () => { marker.hidden = true }, { signal });
  surface.addEventListener('click', event => {
    if (!options.tool()) return;
    event.preventDefault();
    event.stopImmediatePropagation();
  }, { signal, capture: true });
  surface.addEventListener('pointerdown', (start: PointerEvent) => {
    const tool = options.tool();
    if (!tool || start.button !== 0) return;
    start.preventDefault();
    start.stopImmediatePropagation();
    if (tool === 'eraser') { options.erase?.(start.target); return }
    if (tool !== 'pen') return;
    const stroke = { ...options.brush(), points: [locate(start)] };
    const polyline = createPolyline(stroke);
    polyline.dataset.liveInk = 'true';
    layer.append(polyline);
    if (start.isTrusted) surface.setPointerCapture(start.pointerId);
    const events = new AbortController();
    const listener = { signal: AbortSignal.any([events.signal, signal]) };
    const move = (event: PointerEvent) => {
      if (event.pointerId !== start.pointerId || stroke.points.length >= maxPoints) return;
      const point = locate(event), last = stroke.points.at(-1)!;
      if (Math.hypot(point.x - last.x, point.y - last.y) < .0005) return;
      stroke.points.push(point);
      updateLine(polyline, stroke.points);
    };
    const finish = (event: PointerEvent) => {
      if (event.pointerId !== start.pointerId) return;
      if (event.type === 'pointerup') move(event);
      events.abort();
      polyline.remove();
      if (stroke.points.length >= 2 && event.type === 'pointerup') options.commit(stroke);
    };
    surface.addEventListener('pointermove', move, listener);
    surface.addEventListener('pointerup', finish, listener);
    surface.addEventListener('pointercancel', finish, listener);
  }, { capture: true, signal });
  return { layer, marker, draw(strokes: SlideStroke[]) { layer.replaceChildren(...strokes.map(createPolyline)) } };
}

function updateLine(line: SVGPolylineElement, points: readonly Point[]): void {
  line.setAttribute('points', points.map(point => `${point.x * 1000},${point.y * 1000}`).join(' '));
}

export function slideInkCommand(slideId: string, size: { width: number; height: number }, stroke: SlideStroke): Fields {
  const padding = stroke.width * emuPerPoint * .8;
  const scaled = stroke.points.map(point => ({ x: point.x * size.width, y: point.y * size.height }));
  const left = Math.max(0, Math.round(Math.min(...scaled.map(point => point.x)) - padding));
  const top = Math.max(0, Math.round(Math.min(...scaled.map(point => point.y)) - padding));
  const width = Math.max(1, Math.round(Math.min(size.width, Math.max(...scaled.map(point => point.x)) + padding) - left));
  const height = Math.max(1, Math.round(Math.min(size.height, Math.max(...scaled.map(point => point.y)) + padding) - top));
  const points = scaled.map(point => ({ x: clamp((point.x - left) / width), y: clamp((point.y - top) / height) }));
  const canvas = element('canvas');
  const scale = Math.min(1 / 4700, 1600 / Math.max(width, height));
  canvas.width = Math.max(1, Math.ceil(width * scale));
  canvas.height = Math.max(1, Math.ceil(height * scale));
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Could not render the ink fallback');
  ctx.strokeStyle = stroke.color;
  ctx.lineWidth = Math.max(1, stroke.width * emuPerPoint * scale);
  ctx.lineCap = ctx.lineJoin = 'round';
  ctx.beginPath();
  ctx.moveTo(points[0]!.x * canvas.width, points[0]!.y * canvas.height);
  for (const point of points.slice(1)) ctx.lineTo(point.x * canvas.width, point.y * canvas.height);
  ctx.stroke();
  return { kind: 'presentation.addInk', slideId, bounds: { x: left, y: top, width, height }, points,
    color: stroke.color, width: stroke.width, previewBase64: canvas.toDataURL('image/png').split(',')[1] };
}

const clamp = (value: number): number => Math.max(0, Math.min(1, value));
