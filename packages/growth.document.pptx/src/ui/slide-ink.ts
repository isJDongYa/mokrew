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
import { button, element, field } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { previewFrame } from '@mokrew/workbench/ui/pointer-gesture';
import { renderWordInk } from '@mokrew/document/ui/word-ink';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Point = { x: number; y: number; pressure?: number };
type Size = { width: number; height: number };
export type SlideInkBrush = { color: string; width: number; highlighter?: boolean; transparency?: number; outline?: 'line'|'rectangle'|'ellipse' };
export type SlideStroke = SlideInkBrush & { points: Point[] };
export type SlidePointerTool = 'pen' | 'eraser' | 'focus';
const svg = <T extends keyof SVGElementTagNameMap>(name: T) => document.createElementNS('http://www.w3.org/2000/svg', name);
const emuPerPoint = 12700;
const maxPoints = 8192;
const inkOpacity = (brush: SlideInkBrush) => (100 - (brush.transparency ?? 62)) / 100;
const clamp = (value: number): number => Math.max(0, Math.min(1, value));
const inkSize = (size: Size) => ({ width: size.width / emuPerPoint, height: size.height / emuPerPoint });
const scaleInk = (points: readonly Point[], { width, height }: Size) =>
  points.map(point => ({ ...point, x: point.x * width, y: point.y * height }));

function pressureOutline(points: readonly Point[], width: number): string {
  const radii = points.map(point => width * (.35 + .65 * (point.pressure ?? 1)) / 2);
  const position = (x: number, y: number) => x.toFixed(4) + ' ' + y.toFixed(4);
  const contours: string[] = [];
  for (const [index, point] of points.entries()) {
    const radius = itemAt(radii, index);
    const a = position(point.x + radius, point.y), b = position(point.x - radius, point.y);
    const side = radius.toFixed(4) + ' ' + radius.toFixed(4);
    contours.push(`M${a} A${side} 0 1 1 ${b} A${side} 0 1 1 ${a} Z`);
    const next = points[index + 1];
    if (!next) continue;
    const dx = next.x - point.x, dy = next.y - point.y;
    const length = Math.hypot(dx, dy);
    if (!length) continue;
    const tangent = (sample: Point, radius: number) => position(sample.x - dy / length * radius, sample.y + dx / length * radius);
    contours.push('M' + tangent(point, radius) + ' L' + tangent(point, -radius)
      + ' L' + tangent(next, -itemAt(radii, index + 1)) + ' L' + tangent(next, itemAt(radii, index + 1)) + ' Z');
  }
  return contours.join(' ');
}

function paintInk(mark: SVGPathElement | SVGPolylineElement, points: readonly Point[], size: Size, brush: SlideInkBrush): void {
  const scaled = scaleInk(points, size);
  if (mark instanceof SVGPathElement) mark.setAttribute('d', pressureOutline(scaled, brush.width));
  else mark.setAttribute('points', scaled.map(point => `${point.x},${point.y}`).join(' '));
}

function inkMark(stroke: SlideStroke, size: Size): SVGPathElement | SVGPolylineElement {
  const pressure = !stroke.highlighter && stroke.points.some(point => point.pressure !== undefined);
  const mark = pressure ? svg('path') : svg('polyline');
  mark.setAttribute('fill', pressure ? stroke.color : 'none');
  if (pressure) mark.dataset.slidePressureInk = '';
  else {
    mark.setAttribute('stroke', stroke.color);
    mark.setAttribute('stroke-width', String(stroke.width));
    mark.setAttribute('stroke-linecap', 'round');
    mark.setAttribute('stroke-linejoin', 'round');
  }
  if (stroke.highlighter) {
    mark.dataset.slideHighlighter = '';
    mark.setAttribute('opacity', String(inkOpacity(stroke)));
  }
  paintInk(mark, stroke.points, size, stroke);
  return mark;
}

export function openSlideInkBrush(app: Workbench, anchor: HTMLElement, current: SlideInkBrush,
  update: (brush: SlideInkBrush) => void): void {
  const title = officeLabel(app, current.highlighter ? ['荧光笔颜色和宽度', 'Highlighter color and width'] : ['墨迹笔颜色和宽度', 'Ink pen color and width']);
  const panel = element('div', 'menu form-popover office-slide-ink-settings');
  panel.setAttribute('aria-label', title);
  const form = element('form');
  const color = element('input');
  color.type = 'color';
  color.value = current.color;
  const width = element('input');
  width.type = 'number';
  width.min = '.1';
  width.max = '100';
  width.step = 'any';
  width.required = true;
  width.value = String(current.width);
  const colorLabel = officeLabel(app, ['颜色', 'Color']);
  const widthLabel = officeLabel(app, ['宽度（pt）', 'Width (pt)']);
  color.setAttribute('aria-label', colorLabel);
  width.setAttribute('aria-label', widthLabel);
  const sample = svg('svg');
  sample.classList.add('office-slide-ink-sample');
  sample.setAttribute('viewBox', '0 0 240 64');
  sample.setAttribute('role', 'img');
  sample.setAttribute('aria-label', officeLabel(app, ['笔迹预览', 'Stroke preview']));
  const paint = () => sample.replaceChildren(inkMark({
    ...current, color: color.value, width: Math.min(46, (width.valueAsNumber || current.width) * 1.333),
    points: [{ x:.13,y:.58 }, { x:.34,y:.39 }, { x:.62,y:.6 }, { x:.86,y:.42 }],
  }, { width:240,height:64 }));
  form.addEventListener('input', paint);
  paint();
  const cancel = button(app.tr('cancel'), () => dismiss());
  const apply = element('button', 'primary-button', app.tr('confirm'));
  apply.type = 'submit';
  const actions = element('div', 'actions form-popover-actions');
  actions.append(cancel, apply);
  form.append(field(colorLabel, color), field(widthLabel, width), sample, actions);
  form.addEventListener('submit', event => {
    event.preventDefault();
    update({ ...current, color: color.value.toUpperCase(), width: width.valueAsNumber });
    dismiss();
  });
  panel.append(form);
  const dismiss = app.popups.dialog(anchor.getBoundingClientRect(), panel, () => anchor.focus({ preventScroll: true }));
}

export function mountSlideInk(surface: HTMLElement, size: Size, signal: AbortSignal, options: {
  tool: () => SlidePointerTool | undefined;
  brush: () => SlideInkBrush;
  commit: (stroke: SlideStroke) => void;
  erase?: (event: PointerEvent) => void;
  moveFocus?: (marker: HTMLElement, surface: HTMLElement, x: number, y: number) => void;
}) {
  const pointsSize = inkSize(size);
  const layer = svg('svg');
  layer.classList.add('office-slide-ink-layer');
  layer.setAttribute('viewBox', '0 0 ' + pointsSize.width + ' ' + pointsSize.height);
  layer.setAttribute('preserveAspectRatio', 'none');
  layer.setAttribute('aria-hidden', 'true');
  surface.append(layer);
  const marker = element('div', 'office-slide-focus-marker');
  marker.hidden = true;
  marker.setAttribute('aria-hidden', 'true');
  surface.append(marker);
  const locate = (pointer: PointerEvent, rect = surface.getBoundingClientRect()) => {
    const ratio = (value: number, extent: number) => Math.max(0, Math.min(1, value / Math.max(1, extent)));
    return { x: ratio(pointer.clientX - rect.left, rect.width), y: ratio(pointer.clientY - rect.top, rect.height) };
  };
  let cancelStroke: (() => void) | undefined;
  const markerFrame = previewFrame(signal);
  surface.addEventListener('pointermove', event => {
    if (options.tool() !== 'focus') { markerFrame.cancel(); marker.hidden = true; return }
    markerFrame.schedule(() => {
      marker.hidden = options.tool() !== 'focus';
      if (marker.hidden) return;
      const p = locate(event);
      marker.style.left = `${p.x * 100}%`;
      marker.style.top = `${p.y * 100}%`;
      options.moveFocus?.(marker,surface,p.x,p.y);
    });
  }, { signal });
  surface.addEventListener('pointerleave', () => { markerFrame.cancel(); marker.hidden = true; marker.replaceChildren() }, { signal });
  surface.addEventListener('click', event => {
    if (!options.tool()) return;
    event.preventDefault();
    event.stopImmediatePropagation();
  }, { signal, capture: true });
  surface.addEventListener('pointerdown', (start: PointerEvent) => {
    const tool = options.tool();
    const backOfPen = start.pointerType === 'pen' && (start.button === 5 || Boolean(start.buttons & 32));
    if (!tool || start.pointerType === 'touch' || start.button !== 0 && !backOfPen) return;
    start.preventDefault();
    start.stopImmediatePropagation();
    if (tool === 'eraser' || backOfPen) { options.erase?.(start); return }
    if (tool !== 'pen') return;
    cancelStroke?.();
    const rect = surface.getBoundingClientRect();
    const brush = options.brush();
    const sample = (pointer: PointerEvent): Point => ({ ...locate(pointer, rect),
      ...(start.pointerType === 'pen' && !brush.highlighter ? { pressure: Math.round(clamp(pointer.pressure) * 100) / 100 } : {}),
    });
    const origin=sample(start);
    const stroke:SlideStroke = { ...brush, points: [brush.outline ? {x:origin.x,y:origin.y} : origin] };
    const mark = inkMark(stroke, pointsSize);
    mark.dataset.liveInk = 'true';
    layer.append(mark);
    if (start.isTrusted) surface.setPointerCapture(start.pointerId);
    const collect = (event: PointerEvent) => {
      if (stroke.points.length >= maxPoints) return;
      const point = sample(event), last = itemAt(stroke.points, stroke.points.length - 1);
      if (brush.outline) {
        const {x,y}=point;
        const a={x:origin.x,y:origin.y}, b={x,y};
        if (Math.hypot(x-a.x,y-a.y)<.0005) { stroke.points=[a]; return }
        if (brush.outline==='line') stroke.points=[a,b];
        else if (brush.outline==='rectangle') stroke.points=[a,{x,y:a.y},b,{x:a.x,y},a];
        else stroke.points=Array.from({length:97},(_,index)=>{
          const theta=2*Math.PI*index/96;
          return {x:clamp((a.x+x+(x-a.x)*Math.cos(theta))/2), y:clamp((a.y+y+(y-a.y)*Math.sin(theta))/2)};
        });
        return;
      }
      if (Math.hypot(point.x - last.x, point.y - last.y) < .0005) return;
      if (event.type === 'pointerup' && point.pressure === 0 && last.pressure !== undefined) point.pressure = last.pressure;
      stroke.points.push(point);
    };
    cancelStroke = trackPointer(start, signal, (event, preview) => {
      const samples = event.getCoalescedEvents?.();
      for (const sample of samples?.length ? samples : [event]) collect(sample);
      preview(() => paintInk(mark, stroke.points, pointsSize, brush));
    }, event => {
      if (event) collect(event);
      mark.remove();
      cancelStroke = undefined;
      if (!event && surface.hasPointerCapture(start.pointerId)) surface.releasePointerCapture(start.pointerId);
      if (stroke.points.length >= 2 && event && options.tool() === 'pen') options.commit(stroke);
    });
  }, { capture: true, signal });
  return { layer, marker, cancel: () => cancelStroke?.(),
    draw(strokes: SlideStroke[]) { layer.replaceChildren(...strokes.map(stroke => inkMark(stroke, pointsSize))) } };
}

export function renderSlideInk(drawing: Fields, label: string): HTMLElement {
  const ink = object(drawing.ink);
  const trace = records(ink.traces)[0];
  const brush = records(ink.brushes)[0];
  const channels = records(records(ink.traceFormats)[0]?.channels);
  if (trace?.brushRef !== '#penBrush' || trace?.contextRef !== '#penContext' || brush?.id !== 'penBrush'
    || !records(trace.points).length || records(ink.traces).length !== 1
    || channels.length < 2 || !channels.slice(0, 2).every(channel => channel.units === 'cm')) return renderWordInk(drawing, label);
  const view = { width: Math.max(.01, numeric(drawing.width)), height: Math.max(.01, numeric(drawing.height)) };
  const x = view.width * emuPerPoint / 360, y = view.height * emuPerPoint / 360;
  const highlighter = records(brush.properties).some(property => property.name === 'rasterOp' && property.value === 'maskPen');
  const transparency=Number(records(brush.properties).find(field=>field.name==='transparency')?.value);
  const points = records(trace.points).map(point => ({ x: numeric(point.x) / x, y: numeric(point.y) / y,
    ...(typeof point.pressure === 'number' ? { pressure: clamp(point.pressure / 100) } : {}),
  }));
  const surface = element('span', 'word-ink');
  surface.setAttribute('role', 'img');
  surface.setAttribute('aria-label', stringValue(drawing.alt || drawing.name) || label);
  const image = svg('svg');
  image.setAttribute('viewBox', `0 0 ${view.width} ${view.height}`);
  image.setAttribute('aria-hidden', 'true');
  image.append(inkMark({ points, color: stringValue(brush.color), width: numeric(brush.width) * 72 / 2.54, highlighter,
    ...optionalField('transparency', Number.isFinite(transparency) && transparency>=0 && transparency<=100 ? transparency : undefined) }, view));
  surface.append(image);
  return surface;
}

export function slideInkHit(surface: HTMLElement, event: PointerEvent): string | undefined {
  const tolerance = event.pointerType === 'pen' ? 5 : 3;
  const positions = [[0, 0], [0, -tolerance], [0, tolerance], [-tolerance, 0], [tolerance, 0]];
  const paths = [...surface.querySelectorAll<SVGGeometryElement>('.office-slide-ink :is(path, polyline, circle, rect)')].reverse();
  for (const mark of paths) {
    const box = mark.ownerSVGElement?.getBoundingClientRect();
    if (!box) continue;
    if (event.clientX < box.left - 2 * tolerance || event.clientX > box.right + 2 * tolerance
      || event.clientY < box.top - 2 * tolerance || event.clientY > box.bottom + 2 * tolerance) continue;
    const mapping = mark.getScreenCTM()?.inverse();
    if (!mapping) continue;
    const hit = positions.some(([x = 0, y = 0]) => {
      const point = new DOMPoint(event.clientX + x, event.clientY + y).matrixTransform(mapping);
      return mark.isPointInStroke(point) || mark.getAttribute('fill') !== 'none' && mark.isPointInFill(point);
    });
    if (hit) return mark.closest<HTMLElement>('[data-slide-shape]')?.dataset.slideShape;
  }
  return undefined;
}

export function slideInkCommand(slideId: string, size: Size, stroke: SlideStroke) {
  const padding = stroke.width * emuPerPoint * .8;
  const scaled = stroke.points.map(point => ({ x: point.x * size.width, y: point.y * size.height }));
  const left = Math.max(0, Math.round(Math.min(...scaled.map(point => point.x)) - padding));
  const top = Math.max(0, Math.round(Math.min(...scaled.map(point => point.y)) - padding));
  const width = Math.max(1, Math.round(Math.min(size.width, Math.max(...scaled.map(point => point.x)) + padding) - left));
  const height = Math.max(1, Math.round(Math.min(size.height, Math.max(...scaled.map(point => point.y)) + padding) - top));
  const points = scaled.map((point, index) => ({ ...itemAt(stroke.points, index), x: clamp((point.x - left) / width), y: clamp((point.y - top) / height) }));
  const canvas = element('canvas');
  const scale = Math.min(1 / 4700, 1600 / Math.max(width, height));
  canvas.width = Math.max(1, Math.ceil(width * scale));
  canvas.height = Math.max(1, Math.ceil(height * scale));
  const ctx = canvas.getContext('2d');
  if (!ctx) throw new Error('Could not render the ink fallback');
  ctx.strokeStyle = stroke.color;
  ctx.fillStyle = stroke.color;
  if (stroke.highlighter) ctx.globalAlpha = inkOpacity(stroke);
  ctx.lineWidth = Math.max(1, stroke.width * emuPerPoint * scale);
  ctx.lineCap = ctx.lineJoin = 'round';
  const pixelPoints = scaleInk(points, canvas);
  if (!stroke.highlighter && points.some(point => point.pressure !== undefined)) {
    ctx.fill(new Path2D(pressureOutline(pixelPoints, ctx.lineWidth)));
  } else {
    ctx.beginPath();
    ctx.moveTo(itemAt(pixelPoints, 0).x, itemAt(pixelPoints, 0).y);
    for (const point of pixelPoints.slice(1)) ctx.lineTo(point.x, point.y);
    ctx.stroke();
  }
  return { kind: 'presentation.addInk', slideId, bounds: { x: left, y: top, width, height }, points,
    color: stroke.color, width: stroke.width, ...(stroke.highlighter ? { highlighter: true, ...optionalField('transparency', stroke.transparency) } : {}),
    previewBase64: itemAt(canvas.toDataURL('image/png').split(','), 1) };
}
