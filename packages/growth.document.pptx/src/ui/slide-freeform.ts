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
import { itemAt } from '@mokrew/contracts/field-values';
import { snapDrawingLineEndpoint } from '@mokrew/document/drawing/drawing-line';
import { pointerSurfaceDeactivated } from '@mokrew/workbench/ui/pointer-gesture';

type Point = { x: number; y: number };
type Segment = { kind: 'moveTo' | 'lnTo' | 'cubicBezTo'; points: Point[] };
type Tool = 'freeform' | 'curve';
type Freeform = { bounds: Point & { width: number; height: number }; path: { commands: Segment[]; closed: boolean } };

const same = (a: Point, b: Point) => a.x === b.x && a.y === b.y;

function pathSegments(points: readonly Point[], tool: Tool, closed: boolean): Segment[] {
  if (!points.length) return [];
  const first: Segment = { kind: 'moveTo', points: [itemAt(points, 0)] };
  if (tool === 'freeform') return [first, ...points.slice(1).map(point => ({ kind: 'lnTo' as const, points: [point] }))];
  const curve: Segment[] = [first];
  for (let index = 0; index < points.length - Number(!closed); index++) {
    const start = itemAt(points, index);
    const end = itemAt(points, (index + 1) % points.length);
    const before = points[index - 1] ?? (closed ? itemAt(points, points.length - 1) : start);
    const after = itemAt(points, (index + 2) % points.length);
    const next = closed ? after : points[index + 2] ?? end;
    curve.push({ kind: 'cubicBezTo', points: [
      { x: Math.round(start.x + (end.x - before.x) / 6), y: Math.round(start.y + (end.y - before.y) / 6) },
      { x: Math.round(end.x - (next.x - start.x) / 6), y: Math.round(end.y - (next.y - start.y) / 6) },
      end,
    ] });
  }
  return curve;
}

function authoredPath(commands: Segment[], closed: boolean): Freeform {
  const points = commands.flatMap(segment => segment.points);
  const x = Math.min(...points.map(point => point.x)), y = Math.min(...points.map(point => point.y));
  const width = Math.max(1, Math.max(...points.map(point => point.x)) - x);
  const height = Math.max(1, Math.max(...points.map(point => point.y)) - y);
  return {
    bounds: { x, y, width, height },
    path: { closed, commands: commands.map(({ kind, points }) => ({ kind, points: points.map(point => ({ x: point.x - x, y: point.y - y })) })) },
  };
}

export function mountSlideFreeform(surface: HTMLElement, size: { width: number; height: number }, signal: AbortSignal,
  active: () => Tool | undefined, commit: (tool: Tool, drawing: Freeform) => void) {
  const svg = <T extends keyof SVGElementTagNameMap>(name: T) =>
    document.createElementNS('http://www.w3.org/2000/svg', name);
  const overlay = svg('svg');
  overlay.classList.add('office-slide-freeform-preview');
  overlay.setAttribute('viewBox', `0 0 ${size.width} ${size.height}`);
  overlay.setAttribute('aria-hidden', 'true');
  const path = svg('path');
  path.setAttribute('vector-effect', 'non-scaling-stroke');
  const startMarker = svg('circle');
  startMarker.setAttribute('vector-effect', 'non-scaling-stroke');
  overlay.append(path, startMarker);
  const points: Point[] = [];
  let pointer: Point | undefined;

  const within = (event: MouseEvent) => {
    const rect = surface.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const point = {
      x: Math.round((event.clientX - rect.left) / rect.width * size.width),
      y: Math.round((event.clientY - rect.top) / rect.height * size.height),
    };
    const origin = points.at(-1);
    const snapped = event.shiftKey && origin ? snapDrawingLineEndpoint(origin, point) : point;
    const start = points[0];
    const close = start && Math.hypot(
      (point.x - start.x) / size.width * rect.width, (point.y - start.y) / size.height * rect.height,
    ) <= 10;
    const next = close ? start : {
      x: Math.round(Math.min(size.width, Math.max(0, snapped.x))),
      y: Math.round(Math.min(size.height, Math.max(0, snapped.y))),
    };
    return { point: next, close: Boolean(close), radius: 4 * size.width / rect.width };
  };
  const draw = (tool: Tool, radius?: number) => {
    const start = points[0];
    if (!start) return;
    const closed = points.length >= 3 && Boolean(pointer && same(start, pointer));
    const shown = pointer && !closed && !same(itemAt(points, points.length - 1), pointer) ? [...points, pointer] : points;
    const symbols = { moveTo: 'M', lnTo: 'L', cubicBezTo: 'C' };
    const d = pathSegments(shown, tool, closed).map(segment =>
      symbols[segment.kind] + segment.points.map(point => point.x + ',' + point.y).join(' ')).join(' ');
    path.setAttribute('d', d + (closed ? ' Z' : ''));
    startMarker.setAttribute('cx', String(start.x));
    startMarker.setAttribute('cy', String(start.y));
    if (radius !== undefined) startMarker.setAttribute('r', String(radius));
    overlay.toggleAttribute('data-freeform-closed', closed);
    overlay.dataset.freeformPoints = String(points.length);
    if (!overlay.isConnected) surface.append(overlay);
  };
  const reset = () => { points.length = 0; pointer = undefined; overlay.remove() };
  const removeLast = () => {
    const tool = active();
    if (!tool || points.length <= 1) return false;
    points.pop();
    draw(tool);
    return true;
  };
  const complete = (tool: Tool, closed: boolean) => {
    if (points.length < (closed ? 3 : 2)) return;
    const result = authoredPath(pathSegments(points, tool, closed), closed);
    reset();
    commit(tool, result);
  };
  const events = { capture: true, signal };
  surface.addEventListener('pointerdown', event => {
    if (!active() || event.button !== 0 || !event.isPrimary) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    surface.focus({ preventScroll: true });
  }, events);
  surface.addEventListener('pointermove', event => {
    const tool = active();
    if (!tool || !points.length || !event.isPrimary) return;
    const input = within(event);
    if (!input) return;
    pointer = input.point;
    draw(tool, input.radius);
  }, events);
  surface.addEventListener('click', event => {
    const tool = active();
    if (!tool || event.button !== 0 || !event.detail) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    const input = within(event);
    if (!input) return;
    if (input.close && points.length >= 3) { complete(tool, true); return }
    if (points.length < 2047 && (!points.length || !same(itemAt(points, points.length - 1), input.point) && !input.close)) {
      if (!points.some(point => same(point, input.point))) points.push(input.point);
    }
    pointer = undefined;
    if (event.detail >= 2 && points.length >= 2) complete(tool, false);
    else draw(tool, input.radius);
  }, events);
  surface.addEventListener(pointerSurfaceDeactivated, reset, { signal });
  signal.addEventListener('abort', reset, { once: true });
  return { removeLast, reset };
}
