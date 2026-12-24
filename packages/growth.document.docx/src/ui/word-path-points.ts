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
import { isWordGeometry } from './word-geometry-input.js';
import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry-core';
import { button, element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { applyWordConnectedEndpoints, closestWordConnection, wordConnectedEndpoint } from './word-shape-connections.js';
import type { WordConnection, WordConnectorEnd } from './word-shape-connections.js';

export type WordPathPoint = { path: number; step: number; point: number; x: number; y: number;
  connection?: { end: WordConnectorEnd; targetId: string | null; index?: number } };
type Coordinates = { x: number; y: number };
const supported = new Set(['moveTo', 'lnTo', 'quadBezTo', 'cubicBezTo']);

export async function mountWordPathPoints(frame: HTMLElement, vector: SVGSVGElement, drawing: Fields, signal: AbortSignal,
  label: (title: Caption) => string, commit: (change: WordPathPoint) => void): Promise<void> {
  const model = object(drawing.geometryDetail);
  const view = object(object(drawing.geometryDetail).view);
  const width = numeric(view.width), height = numeric(view.height);
  if (!isWordGeometry(model)) return;
  const source = model.source;
  if (model.kind !== 'custom' || !source || width <= 0 || height <= 0 || drawing.noEditPoints === true) return;
  const { resolveDrawingShapeGeometry } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (signal.aborted) return;
  const controls = element('span', 'word-path-points');
  controls.contentEditable = 'false';
  const paths = Array.from(vector.querySelectorAll<SVGPathElement>(':scope > path'));
  const original = paths.map(path => path.getAttribute('d') ?? '');
  const project = (geometry: NonNullable<DrawingGeometrySource['source']>) => {
    const preview = resolveDrawingShapeGeometry({ ...model, source: geometry }, width, height);
    if ('paths' in preview) paths.forEach((path, at) => path.setAttribute('d', preview.paths[at]?.d ?? ''));
  };
  let drag: AbortController | undefined;
  const exit = () => {
    drag?.abort();
    delete frame.dataset.wordPathEdit;
  };
  const observer = new MutationObserver(() => { if (!frame.hasAttribute('data-selected')) exit() });
  observer.observe(frame, { attributes: true, attributeFilter: ['data-selected'] });
  signal.addEventListener('abort', () => { observer.disconnect(); exit() }, { once: true });
  frame.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || !frame.hasAttribute('data-word-path-edit')) return;
    event.preventDefault();
    event.stopPropagation();
    exit();
    frame.focus({ preventScroll: true });
  }, { signal });
  const svg = 'http://www.w3.org/2000/svg';
  const guides = document.createElementNS(svg, 'svg');
  guides.setAttribute('class', 'word-path-tangents');
  guides.setAttribute('aria-hidden', 'true');
  guides.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  guides.setAttribute('preserveAspectRatio', 'none');
  for (const path of records(object(drawing.geometryDetail).paths)) {
    const index = numeric(path.index);
    const nativePath = source.paths[index];
    const sx = numeric(path.width) / width, sy = numeric(path.height) / height;
    if (!nativePath || sx <= 0 || sy <= 0) continue;
    // Quadratic curves share one control for both tangents. A cubic
    // curve has one control at each end. Keep the guides in the same
    // local coordinates as the handles, not in the saved path geometry.
    const tangents = new Map<string, ((at: Coordinates) => void)[]>();
    const join = (start: string, end: string) => {
      const line = document.createElementNS(svg, 'line');
      for (const [key, side] of [[start, '1'], [end, '2']] as const) {
        const updates = tangents.get(key) ?? [];
        updates.push(at => {
          line.setAttribute('x' + side, String(at.x));
          line.setAttribute('y' + side, String(at.y));
        });
        tangents.set(key, updates);
      }
      guides.append(line);
    };
    nativePath.commands.forEach(({ kind, points }, step) => {
      const end = kind === 'cubicBezTo' ? 2 : kind === 'quadBezTo' ? 1 : 0;
      if (!end || points.length !== end + 1) return;
      const prior = nativePath.commands[step - 1];
      if (prior && supported.has(prior.kind) && prior.points.length) {
        join((step - 1) + ':' + (prior.points.length - 1), step + ':0');
      }
      join(step + ':' + (end - 1), step + ':' + end);
    });
    const last = nativePath.commands.findLastIndex(step => supported.has(step.kind));
    for (const item of records(path.points)) {
      if (typeof item.kind !== 'string' || !supported.has(item.kind)) continue;
      const step = numeric(item.step), point = numeric(item.point);
      const native = nativePath.commands[step]?.points[point];
      if (!native) continue;
      const role = item.control === true ? 'control' : !nativePath.commands.some(step => step.kind === 'close')
        && (item.kind === 'moveTo' || step === last) ? 'endpoint' : 'vertex';
      const end = drawing.connector && index === 0 && role === 'endpoint'
        ? (item.kind === 'moveTo' ? 'start' : 'end') : undefined;
      const title = role === 'control' ? label(['曲线控制点', 'Curve control point'])
        : role === 'endpoint' ? label(['路径端点', 'Path endpoint']) : label(['路径顶点', 'Path vertex']);
      const handle = button(title + ' ' + [index, step, point].map(value => value + 1).join('.'), () => {}, undefined, 'word-path-point');
      handle.textContent = '';
      handle.dataset.wordPathPoint = [index, step, point].join(':');
      handle.dataset.wordPathKind = role;
      handle.title = title;
      const base = { x: numeric(item.x), y: numeric(item.y) };
      let at = end && wordConnectedEndpoint(frame, end) || base;
      const place = ({ x, y }: Coordinates) => {
        handle.style.left = x / width * 100 + '%';
        handle.style.top = y / height * 100 + '%';
        tangents.get(step + ':' + point)?.forEach(update => update({ x, y }));
      };
      const change = ({ x, y }: Coordinates): WordPathPoint => ({ path: index, step, point, x: Math.round(x * sx), y: Math.round(y * sy) });
      const apply = (point: Coordinates, linked?: WordConnection) => {
        const result = change(point);
        const previous = end && object(object(drawing.connector)[end]);
        if (end) result.connection = linked ? { end, targetId: linked.targetId, index: linked.index } : { end, targetId: null };
        if (result.x !== Math.round(numeric(item.nativeX)) || result.y !== Math.round(numeric(item.nativeY))
          || previous && (previous.targetId !== linked?.targetId || previous.index !== linked?.index)) commit(result);
      };
      place(at);
      if (end) frame.addEventListener('word-connector-layout', () => {
        at = wordConnectedEndpoint(frame, end) ?? base;
        place(at);
      }, { signal });
      handle.addEventListener('pointerdown', event => {
        if (event.button !== 0 || drag) return;
        const inverse = vector.getScreenCTM()?.inverse();
        if (!inverse) return;
        event.preventDefault();
        event.stopPropagation();
        handle.focus({ preventScroll: true });
        const start = new DOMPoint(event.clientX, event.clientY).matrixTransform(inverse);
        const local = (pointer: PointerEvent) => {
          const current = new DOMPoint(pointer.clientX, pointer.clientY).matrixTransform(inverse);
          return { x: at.x + current.x - start.x, y: at.y + current.y - start.y };
        };
        const draft = structuredClone(source);
        const vertex = draft.paths[index]?.commands[step]?.points[point];
        if (!vertex) return;
        const controller = drag = new AbortController();
        const candidate = element('span', 'word-connector-site');
        candidate.setAttribute('aria-hidden', 'true');
        const stage = frame.closest('.document-body');
        const attachment = (pointer: PointerEvent) => end ? closestWordConnection(frame, { x: pointer.clientX, y: pointer.clientY }) : undefined;
        handle.addEventListener('lostpointercapture', () => controller.abort(), { once: true, signal: controller.signal });
        let active = false;
        let animation = 0;
        trackPointer(event, controller.signal, pointer => {
          if (!active && Math.hypot(pointer.clientX - event.clientX, pointer.clientY - event.clientY) < 4) return;
          if (!active) {
            handle.setPointerCapture(event.pointerId);
            frame.dataset.wordPathDrag = '';
          }
          active = true;
          pointer.preventDefault();
          pointer.stopPropagation();
          cancelAnimationFrame(animation);
          animation = requestAnimationFrame(() => {
            const nearby = attachment(pointer);
            const where = nearby?.local ?? local(pointer);
            if (nearby && stage) {
              candidate.style.left = nearby.x + 'px';
              candidate.style.top = nearby.y + 'px';
              candidate.title = label(['连接到', 'Connect to']) + ' ' + nearby.label;
              if (!candidate.isConnected) stage.append(candidate);
            } else candidate.remove();
            const value = change(where);
            vertex.x = String(value.x);
            vertex.y = String(value.y);
            if (drawing.connector) applyWordConnectedEndpoints(frame, draft, end || undefined);
            project(draft);
            place(where);
          });
        }, done => {
          drag = undefined;
          controller.abort();
          cancelAnimationFrame(animation);
          candidate.remove();
          delete frame.dataset.wordPathDrag;
          if (handle.hasPointerCapture(event.pointerId)) handle.releasePointerCapture(event.pointerId);
          if (drawing.connector) {
            const restored = structuredClone(source);
            applyWordConnectedEndpoints(frame, restored);
            project(restored);
          } else paths.forEach((path, at) => path.setAttribute('d', itemAt(original, at)));
          place(at);
          if (active && done) {
            const nearby = attachment(done);
            apply(nearby?.local ?? local(done), nearby);
          }
          if (!done) {
            const remainsSelected = frame.hasAttribute('data-selected');
            exit();
            if (remainsSelected && !signal.aborted && frame.isConnected) frame.focus({ preventScroll: true });
          }
        });
      }, { signal });
      handle.addEventListener('keydown', event => {
        const offsets: Record<string, [number, number]> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
        const step = offsets[event.key];
        if (!step || event.isComposing) return;
        event.preventDefault();
        event.stopPropagation();
        const size = event.shiftKey ? .1 : .01;
        apply({ x: at.x + step[0] * size * width, y: at.y + step[1] * size * height });
      }, { signal });
      controls.append(handle);
    }
  }
  if (!controls.childElementCount) return;
  if (guides.childElementCount) controls.prepend(guides);
  frame.dataset.wordPathEditable = '';
  frame.append(controls);
}
