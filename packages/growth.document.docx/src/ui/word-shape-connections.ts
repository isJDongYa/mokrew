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
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';

export type WordConnectorEnd = 'start' | 'end';
export type WordConnection = { targetId: string; index: number };
type Shape = { frame: HTMLElement; vector: SVGSVGElement; drawing: Fields };
type PathSource = NonNullable<DrawingGeometrySource['source']>;
type Position = { x: number; y: number };
const shapes = new WeakMap<HTMLElement, Shape>();
const steps = new Set(['moveTo', 'lnTo', 'quadBezTo', 'cubicBezTo']);

export function rememberWordShape(frame: HTMLElement, vector: SVGSVGElement, drawing: Fields) {
  shapes.set(frame, { frame, vector, drawing });
  if (drawing.connector) frame.dataset.wordConnector = '';
}

export function copyWordShapeGeometry(source: ParentNode, clone: ParentNode): void {
  if (!source.querySelector('[data-word-connector]')) return;
  const originals = [...source.querySelectorAll<HTMLElement>('[data-word-native-shape]')];
  clone.querySelectorAll<HTMLElement>('[data-word-native-shape]').forEach((frame, index) => {
    const original = shapes.get(itemAt(originals, index));
    const vector = frame.querySelector<SVGSVGElement>(':scope > svg');
    if (original && vector) rememberWordShape(frame, vector, original.drawing);
  });
}

const graphOn = (element: Element): HTMLElement | null => element.closest('.office-page');

function toLocal(frame: HTMLElement, point: Position): Position | undefined {
  const transform = shapes.get(frame)?.vector.getScreenCTM();
  if (!transform) return;
  const at = new DOMPoint(point.x, point.y).matrixTransform(transform.inverse());
  if (Number.isFinite(at.x) && Number.isFinite(at.y)) return { x: at.x, y: at.y };
  return undefined;
}

function sitesOn(shape: Shape) {
  const matrix = shape.vector.getScreenCTM();
  const targetId = shape.frame.dataset.wordNativeShape;
  if (!matrix || !targetId) return [];
  return records(object(shape.drawing.geometryDetail).connections).map((site, index) => {
    const at = new DOMPoint(numeric(site.x), numeric(site.y)).matrixTransform(matrix);
    return { targetId, index, x: at.x, y: at.y, label: stringValue(shape.drawing.name || shape.drawing.alt) };
  });
}

export function closestWordConnection(frame: HTMLElement, at: Position) {
  const paper = graphOn(frame);
  if (!paper) return;
  let closest: { local: Position | undefined; targetId: string; index: number; x: number; y: number; label: string } | undefined;
  let distance = 12;
  for (const node of paper.querySelectorAll<HTMLElement>('[data-word-native-shape]:not([data-word-connector]):not([hidden])')) {
    const shape = shapes.get(node);
    if (!shape || node === frame) continue;
    for (const site of sitesOn(shape)) {
      const delta = Math.hypot(site.x - at.x, site.y - at.y);
      if (delta >= distance) continue;
      distance = delta;
      closest = { ...site, local: toLocal(frame, site) };
    }
  }
  return closest?.local ? closest : undefined;
}

export function wordConnectedEndpoint(frame: HTMLElement, end: WordConnectorEnd): Position | undefined {
  const props = object(shapes.get(frame)?.drawing.connector);
  const id = stringValue(object(props[end]).targetId);
  const index = numeric(object(props[end]).index);
  const other = id && graphOn(frame)?.querySelector<HTMLElement>('[data-word-native-shape="' + CSS.escape(id) + '"]:not([hidden])');
  const shape = other && shapes.get(other);
  const site = shape && sitesOn(shape).find(candidate => candidate.index === index);
  return site ? toLocal(frame, site) : undefined;
}

export function applyWordConnectedEndpoints(frame: HTMLElement, draft: PathSource, omit?: WordConnectorEnd): boolean {
  const info = shapes.get(frame);
  const path = draft.paths[0];
  const projection = records(object(info?.drawing.geometryDetail).paths)[0];
  const viewport = object(object(info?.drawing.geometryDetail).view);
  if (!path || !projection || !info?.drawing.connector) return false;
  const horizontal = numeric(projection.width) / numeric(viewport.width);
  const vertical = numeric(projection.height) / numeric(viewport.height);
  if (!(horizontal > 0 && vertical > 0)) return false;
  let adjusted = false;
  for (const end of ['start', 'end'] as const) {
    if (end === omit) continue;
    const found = wordConnectedEndpoint(frame, end);
    const point = end === 'start' ? path.commands[0]?.points[0] : path.commands.findLast(item => steps.has(item.kind))?.points.at(-1);
    if (!found || !point) continue;
    point.x = String(Math.round(found.x * horizontal));
    point.y = String(Math.round(found.y * vertical));
    adjusted = true;
  }
  return adjusted;
}

function paintWordConnections(root: HTMLElement, resolve: typeof import('@mokrew/document/drawing/shape-geometry-core')['resolveDrawingShapeGeometry']) {
  for (const node of root.querySelectorAll<HTMLElement>('[data-word-connector]:not([data-word-path-drag])')) {
    if (!node.getClientRects().length) continue;
    const registered = shapes.get(node);
    if (!registered) continue;
    const fields = object(registered.drawing.geometryDetail);
    const viewport = object(fields.view);
    const geometry = fields;
    if (!isWordGeometry(geometry) || !geometry.source) continue;
    const draft = structuredClone(geometry.source);
    applyWordConnectedEndpoints(node, draft);
    const resolved = resolve({ ...geometry, source: draft }, numeric(viewport.width), numeric(viewport.height));
    if ('paths' in resolved) {
      registered.vector.querySelectorAll(':scope > path').forEach((path, index) => {
        const next = resolved.paths[index]?.d;
        if (next && path.getAttribute('d') !== next) path.setAttribute('d', next);
      });
      node.dispatchEvent(new Event('word-connector-layout'));
    }
  }
}

export async function projectWordDrawingConnections(root: HTMLElement, signal: AbortSignal): Promise<void> {
  if (!root.querySelector('[data-word-connector]')) return;
  const { resolveDrawingShapeGeometry } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (!signal.aborted) paintWordConnections(root, resolveDrawingShapeGeometry);
}

export async function placeWordDrawingConnections(root: HTMLElement, signal: AbortSignal) {
  const { resolveDrawingShapeGeometry } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (signal.aborted) return;
  let frame = 0;
  const paint = () => {
    frame = 0;
    paintWordConnections(root, resolveDrawingShapeGeometry);
  };
  const invalidate = () => { if (!frame) frame = requestAnimationFrame(paint) };
  const observer = new MutationObserver(invalidate);
  observer.observe(root, { childList: true, subtree: true });
  const size = new ResizeObserver(invalidate);
  size.observe(root);
  root.addEventListener('scroll', invalidate, { signal });
  signal.addEventListener('abort', () => { observer.disconnect(); size.disconnect(); cancelAnimationFrame(frame) }, { once: true });
  invalidate();
}
