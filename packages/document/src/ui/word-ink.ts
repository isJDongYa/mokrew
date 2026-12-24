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
import { isObject, itemAt, numeric, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

const svg = 'http://www.w3.org/2000/svg';
const lengths: Record<string, number> = { pt:1, mm:72/25.4, cm:72/2.54, in:72, px:0.75 };

export function renderWordInk(drawing: Fields, label: string): HTMLElement {
  const ink = isObject(drawing.ink) ? drawing.ink : undefined;
  const surface = element('span', 'word-ink');
  surface.dataset.wordInk = stringValue(drawing.drawingId ?? drawing.id);
  surface.setAttribute('role', 'img');
  surface.setAttribute('aria-label', stringValue(drawing.alt || drawing.name) || label);
  const width = Math.max(1, numeric(drawing.width) || 180);
  const height = Math.max(1, numeric(drawing.height) || 72);
  surface.style.inlineSize = width + 'pt';
  surface.style.blockSize = height + 'pt';

  const image = document.createElementNS(svg, 'svg');
  image.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  image.setAttribute('aria-hidden', 'true');
  surface.append(image);

  const brushes = records(ink?.brushes);
  const contexts = new Map(records(ink?.contexts).map(entry => ['#' + stringValue(entry.id), entry]));
  const brushReferences = new Map(brushes.map(entry => ['#' + stringValue(entry.id), entry]));
  const traces = records(ink?.traces).filter(trace => trace.type !== 'penUp');
  const brushFor = (trace: Fields): Fields | undefined => {
    const explicit = brushReferences.get(stringValue(trace.brushRef));
    if (explicit) return explicit;
    const visited = new Set<string>();
    let reference = stringValue(trace.contextRef);
    while (reference && !visited.has(reference)) {
      visited.add(reference);
      const context = contexts.get(reference);
      const brush = brushReferences.get(stringValue(context?.brushRef));
      if (brush) return brush;
      reference = stringValue(context?.contextRef);
    }
    return brushes[0];
  };
  const strokes = traces.map(trace => {
    const brush = brushFor(trace);
    const authored = records(brush?.properties).find(property => property.name === 'width');
    const units = lengths[stringValue(authored?.units)] ?? 1;
    const stroke = Math.max(0.1, Math.min(Math.min(width, height) / 2, (numeric(brush?.width) || 2) * units));
    const shade = stringValue(brush?.color);
    return {
      stroke, color: CSS.supports('color', shade) ? shade : '#1f2937',
      square: brush?.tip === 'rectangle',
      points: records(trace.points).filter((point): point is { x: number; y: number } => typeof point.x === 'number' && Number.isFinite(point.x)
        && typeof point.y === 'number' && Number.isFinite(point.y)),
    };
  }).filter(trace => trace.points.length);
  if (!strokes.length) return surface;

  let left = Infinity, right = -Infinity, top = Infinity, bottom = -Infinity, widest = 0;
  for (const trace of strokes) {
    widest = Math.max(widest, trace.stroke);
    for (const point of trace.points) {
      left = Math.min(left, point.x);
      right = Math.max(right, point.x);
      top = Math.min(top, point.y);
      bottom = Math.max(bottom, point.y);
    }
  }
  const spanX = right - left, spanY = bottom - top;
  if (!Number.isFinite(spanX) || !Number.isFinite(spanY)) return surface;
  const inset = Math.max(Math.min(width, height) * 0.025, widest * 0.75);
  const scale = Math.min((width - 2 * inset) / Math.max(1, spanX), (height - 2 * inset) / Math.max(1, spanY));
  const x0 = (width - spanX * scale) / 2;
  const y0 = (height - spanY * scale) / 2;
  const x = (value: number) => x0 + (value - left) * scale;
  const y = (value: number) => y0 + (value - top) * scale;

  for (const trace of strokes) {
    if (trace.points.length === 1) {
      const point = itemAt(trace.points, 0);
      const dot = document.createElementNS(svg, trace.square ? 'rect' : 'circle');
      if (trace.square) {
        dot.setAttribute('x', String(x(point.x) - trace.stroke / 2));
        dot.setAttribute('y', String(y(point.y) - trace.stroke / 2));
        dot.setAttribute('width', String(trace.stroke));
        dot.setAttribute('height', String(trace.stroke));
      } else {
        dot.setAttribute('cx', String(x(point.x)));
        dot.setAttribute('cy', String(y(point.y)));
        dot.setAttribute('r', String(trace.stroke / 2));
      }
      dot.setAttribute('fill', trace.color);
      image.append(dot);
      continue;
    }
    const stroke = document.createElementNS(svg, 'polyline');
    stroke.setAttribute('points', trace.points.map(point => x(point.x) + ',' + y(point.y)).join(' '));
    stroke.setAttribute('fill', 'none');
    stroke.setAttribute('stroke', trace.color);
    stroke.setAttribute('stroke-width', String(trace.stroke));
    stroke.setAttribute('stroke-linejoin', trace.square ? 'bevel' : 'round');
    stroke.setAttribute('stroke-linecap', trace.square ? 'square' : 'round');
    image.append(stroke);
  }
  return surface;
}
