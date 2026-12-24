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
import type { SlideCommand } from './slide-command.js';
import { isSlideGeometrySource } from './slide-geometry-source.js';
import { fitDrawingLine, isStraightDrawingLinePreset, snapDrawingLineEndpoint } from '@mokrew/document/drawing/drawing-line';
import type { SlideDrawingLocations } from './slide-selection-transform.js';
import { pointInParent } from '@mokrew/pptx-shared/drawing-frame';
import type { DrawingTransform } from '@mokrew/pptx-shared/drawing-frame';
import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry-core';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideShapeBounds, suppressSlideGestureClick } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Point = { x: number; y: number };
type Reference = { shapeId: string; index: number };
type Endpoint = 'start' | 'end';
type Site = { reference: Reference; shape: HTMLElement; vector: SVGSVGElement; position: DOMPoint };
const namespace = 'http://www.w3.org/2000/svg';
type ConnectorPreview = (moving?: ReadonlySet<HTMLElement>, drafts?: ReadonlyMap<HTMLElement, DrawingTransform>) => void;
const followers = new WeakMap<HTMLElement, Set<ConnectorPreview>>();

export function isSlideLineShape(shape: Fields): boolean {
  return shape.type === 'connector' || (shape.type === 'shape' && isStraightDrawingLinePreset(object(shape.geometry).preset));
}

export function previewFollowingSlideConnectors(canvas: HTMLElement, moving?: ReadonlySet<HTMLElement>,
  drafts?: ReadonlyMap<HTMLElement, DrawingTransform>): void {
  for (const update of followers.get(canvas) ?? []) update(moving, drafts);
}

export async function mountSlideConnectorHandles(app: Workbench, node: HTMLElement, canvas: HTMLElement, vector: SVGSVGElement,
  shape: Fields, drawings: SlideDrawingLocations, size: { width: number; height: number }, signal: AbortSignal, commit: (command: SlideCommand) => void): Promise<void> {
  const locks = object(shape.locks);
  if (locks.noMove || locks.noResize || locks.noRot || locks.noChangeAspect || locks.noEditPoints) return;
  const { resolveDrawingShapeGeometry } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (signal.aborted) return;

  const model: DrawingGeometrySource = isSlideGeometrySource(shape.geometry) ? shape.geometry : { kind: 'preset', adjustments: [] };
  const bounds = slideShapeBounds(shape);
  const inverted = model.preset === 'lineInv';
  const connector = shape.type === 'connector';
  const straight = !connector || model.preset === 'straightConnector1';
  const localEndpoints = ({ bounds }: DrawingTransform) => ({
    start: new DOMPoint(0, inverted ? bounds.height : 0), end: new DOMPoint(bounds.width, inverted ? 0 : bounds.height),
  });
  const authored: DrawingTransform = { bounds, rotation: numeric(shape.rotation),
    flipHorizontal: Boolean(shape.flipHorizontal), flipVertical: Boolean(shape.flipVertical) };
  const local = localEndpoints(authored);
  const connection = (data: unknown): Reference | null => {
    const link = object(data);
    return typeof link.shapeId === 'string' && typeof link.index === 'number' ? { shapeId: link.shapeId, index: link.index } : null;
  };
  const links = { start: connection(shape.startConnection), end: connection(shape.endConnection) };
  const location = drawings.get(stringValue(shape.id));
  if (!location || location.shape !== shape) return;
  const parentToLocal = ({ bounds, rotation, flipHorizontal, flipVertical }: DrawingTransform) =>
    new DOMMatrix().translate(bounds.x + bounds.width / 2, bounds.y + bounds.height / 2)
      .rotate(rotation ?? 0).scale(flipHorizontal ? -1 : 1, flipVertical ? -1 : 1)
      .translate(-bounds.width / 2, -bounds.height / 2).inverse();
  const originalParentToLocal = parentToLocal(authored);
  const parentToScreen = (draft?: DrawingTransform) => {
    const matrix = vector.getScreenCTM();
    if (!matrix) return;
    return new DOMMatrix([matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f])
      .multiply(draft ? parentToLocal(draft) : originalParentToLocal);
  };
  const endpointAt = (edge: Endpoint, draft?: DrawingTransform) => {
    const matrix = vector.getScreenCTM();
    return matrix && (draft ? localEndpoints(draft) : local)[edge].matrixTransform(matrix);
  };
  function sites(target: Fields, only?: number, drafts?: ReadonlyMap<HTMLElement, DrawingTransform>): Site[] {
    const id = stringValue(target.id);
    if (!id || id === shape.id || target.hidden === true || (only === undefined && object(target.locks).noSelect)) return [];
    const box = canvas.querySelector<HTMLElement>('[data-slide-shape="' + CSS.escape(id) + '"]');
    const geometry = box?.querySelector<SVGSVGElement>(':scope > .office-slide-geometry');
    if (!box || !geometry || !geometry.getClientRects().length) return [];
    const authored = object(target.geometry);
    const draft = drafts?.get(box)?.bounds;
    const before = draft && slideShapeBounds(target);
    const geometrySources: Fields = draft && before && isSlideGeometrySource(authored) && (draft.width !== before.width || draft.height !== before.height)
      ? object(resolveDrawingShapeGeometry(authored, draft.width, draft.height)) : authored;
    return records(geometrySources.connections).flatMap((at, index) => only === undefined || only === index
      ? [{ reference: { shapeId: id, index }, position: new DOMPoint(numeric(at.x), numeric(at.y)), shape: box, vector: geometry }] : []);
  }
  const attachedSite = (edge: Endpoint, drafts?: ReadonlyMap<HTMLElement, DrawingTransform>) => {
    const link = links[edge];
    const peer = link && drawings.get(link.shapeId)?.shape;
    return peer && link ? sites(peer, link.index, drafts)[0] : undefined;
  };
  const screenSite = (site: Site) => {
    const matrix = site.vector.getScreenCTM();
    return matrix && site.position.matrixTransform(matrix);
  };
  const preview = document.createElementNS(namespace, 'svg');
  preview.classList.add('office-slide-connector-preview');
  preview.setAttribute('aria-hidden', 'true');
  const group = document.createElementNS(namespace, 'g');
  preview.append(group);
  const visibility = vector.style.visibility;
  function restore(): void {
    if (!preview.isConnected) return;
    preview.remove();
    vector.style.visibility = visibility;
  }
  function paint(start: Point, end: Point, draft?: DrawingTransform): void {
    const parent = parentToScreen(draft);
    const paper = canvas.getBoundingClientRect();
    if (!parent || !paper.width || !paper.height) return;
    const inverse = parent.inverse();
    const first = new DOMPoint(start.x, start.y).matrixTransform(inverse);
    const last = new DOMPoint(end.x, end.y).matrixTransform(inverse);
    if (![first.x, first.y, last.x, last.y].every(Number.isFinite)) return;
    const fixed = fitDrawingLine(first, last, inverted, 0);
    const { x, y, width, height } = fixed.bounds;
    const rotation = new DOMMatrix().translate(-paper.left, -paper.top).multiply(parent)
      .translate(x + (fixed.flipHorizontal ? width : 0), y + (fixed.flipVertical ? height : 0))
      .scale(fixed.flipHorizontal ? -1 : 1, fixed.flipVertical ? -1 : 1);
    const outline = resolveDrawingShapeGeometry(model, width, height);
    if (!('paths' in outline)) return;
    preview.setAttribute('viewBox', `0 0 ${paper.width} ${paper.height}`);
    group.setAttribute('transform', rotation.toString());
    for (const [index, path] of outline.paths.entries()) {
      let stroke = group.children[index];
      if (!stroke) {
        stroke = document.createElementNS(namespace, 'path');
        stroke.setAttribute('vector-effect', 'non-scaling-stroke');
        group.append(stroke);
      }
      stroke.setAttribute('d', path.d);
    }
    while (group.childElementCount > outline.paths.length) group.lastElementChild?.remove();
    if (!preview.isConnected) canvas.append(preview);
    vector.style.visibility = 'hidden';
  }
  if (connector && (links.start || links.end)) {
    const update: ConnectorPreview = (moving, drafts) => {
      if (!moving) { restore(); return }
      const start = attachedSite('start', drafts), end = attachedSite('end', drafts);
      const includes = (target: HTMLElement) => [...moving].some(owner => owner.contains(target));
      const connectorMoves = includes(node);
      const draft = drafts?.get(node);
      if (!draft && ![start, end].some(site => site && includes(site.shape) !== connectorMoves)) { restore(); return }
      const first = (start && screenSite(start)) ?? endpointAt('start', draft);
      const last = (end && screenSite(end)) ?? endpointAt('end', draft);
      if (first && last) paint(first, last, draft);
    };
    const set = followers.get(canvas) ?? new Set<ConnectorPreview>();
    set.add(update);
    followers.set(canvas, set);
    signal.addEventListener('abort', () => { set.delete(update); restore() }, { once: true });
  }

  const handles = element('div', 'office-slide-connector-handles');
  const extent = vector.viewBox.baseVal;
  for (const edge of ['start', 'end'] as const) {
    const handle = element('button', 'office-slide-connector-handle');
    handle.type = 'button';
    handle.dataset.connectorEnd = edge;
    handle.style.left = local[edge].x / extent.width * 100 + '%';
    handle.style.top = local[edge].y / extent.height * 100 + '%';
    const label = edge === 'start' ? officeLabel(app, ['连接线起点', 'Connector start']) : officeLabel(app, ['连接线终点', 'Connector end']);
    handle.setAttribute('aria-label', label);
    const link = links[edge];
    if (link) {
      const name = stringValue(drawings.get(link.shapeId)?.shape.name) || link.shapeId;
      handle.dataset.connectorAttached = '';
      handle.setAttribute('aria-description', officeLabel(app, [`已连接到 ${name}`, `Connected to ${name}`]));
    }
    handle.title = label;
    handle.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      const fixed = edge === 'start' ? 'end' : 'start';
      const paper = canvas.getBoundingClientRect();
      if (!paper.width || !paper.height) return;
      // The rendered SVG can be wider than an axis-aligned line. Only project the pointer displacement.
      const anchor = pointInParent(authored, local[fixed]);
      const opposite = location.toPage.transformPoint(anchor);
      const original = location.toPage.transformPoint(pointInParent(authored, local[edge]));
      const candidates = connector ? [...drawings.values()].flatMap(peer => sites(peer.shape)) : [];
      const overlay = element('div', 'office-slide-connector-sites');
      const dots = candidates.map(site => {
        const dot = element('span', 'office-slide-connection-site');
        const { shapeId, index } = site.reference;
        dot.dataset.connectionShape = shapeId;
        dot.dataset.connectionSite = String(index);
        overlay.append(dot);
        return dot;
      });
      const screenPoint = (point: Point) => ({
        x: paper.left + point.x * paper.width / size.width, y: paper.top + point.y * paper.height / size.height,
      });
      const fixedScreen = screenPoint(opposite);
      const measure = (pointer: PointerEvent, shift = pointer.shiftKey) => {
        const raw = {
          x: original.x + (pointer.clientX - start.clientX) * size.width / paper.width,
          y: original.y + (pointer.clientY - start.clientY) * size.height / paper.height,
        };
        const free = screenPoint(raw);
        const documentPoint = straight && shift ? snapDrawingLineEndpoint(opposite, raw) : raw;
        let point = screenPoint(documentPoint);
        let reference: Reference | null = null;
        let closest = 16;
        let active = -1;
        candidates.forEach((site, index) => {
          const at = screenSite(site);
          if (!at) return;
          const dot = itemAt(dots, index);
          dot.style.left = (at.x - paper.left) / paper.width * 100 + '%';
          dot.style.top = (at.y - paper.top) / paper.height * 100 + '%';
          const distance = Math.hypot(free.x - at.x, free.y - at.y);
          if (distance >= closest) return;
          closest = distance;
          active = index;
          point = at;
          reference = site.reference;
        });
        dots.forEach((dot, index) => dot.classList.toggle('office-active-connection-site', index === active));
        return { point, reference, documentPoint };
      };
      if (candidates.length) canvas.append(overlay);
      measure(start);
      let pointer = start, moved = false;
      const paintPointer = (pointer: PointerEvent, shift = pointer.shiftKey) => {
        const { point } = measure(pointer, shift);
        paint(edge === 'start' ? point : fixedScreen, edge === 'end' ? point : fixedScreen);
      };
      trackPointer(start, signal, (event, preview) => {
        pointer = event;
        if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 2) return;
        moved = true;
        preview(() => paintPointer(event));
      }, finish => {
        restore();
        overlay.remove();
        if (moved && start.isTrusted) suppressSlideGestureClick(start.pointerId);
        if (!finish || !moved) return;
        const { documentPoint, reference } = measure(finish);
        if (connector) {
          const { x, y } = documentPoint;
          const free = reference ? {} : { [edge + 'Point']: { x: Math.round(x), y: Math.round(y) } };
          commit({ kind: 'presentation.setConnectorConnections', startConnection: edge === 'start' ? reference : links.start,
            endConnection: edge === 'end' ? reference : links.end, ...free });
        } else {
          const moving = location.fromPage.transformPoint(documentPoint);
          const next = fitDrawingLine(edge === 'start' ? moving : anchor, edge === 'end' ? moving : anchor, inverted, 0);
          if (Object.values(next.bounds).every(Number.isSafeInteger)) commit({ kind: 'presentation.setShapeTransform', ...next });
        }
      }, undefined, (event, preview) => {
        if (straight && moved && event.key === 'Shift') preview(() => paintPointer(pointer, event.shiftKey));
      });
    }, { signal });
    handles.append(handle);
  }
  node.append(handles);
}
