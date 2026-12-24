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
import { button, cursor, element } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideGroupTarget, slideSelectionRoots, slideShapeBounds, slideTargets, suppressSlideGestureClick } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import type { PointerPreview } from '@mokrew/workbench/ui/pointer-gesture';
import { slideEdgeScroll, slideGestureReadout, slidePointerCoordinates } from './slide-canvas-coordinates.js';
import { previewFrame } from '@mokrew/workbench/ui/pointer-gesture';
import { isSlideLineShape, previewFollowingSlideConnectors } from './slide-connector-controls.js';
import { perpendicular, slideMoveSnapping, spacingBand } from './slide-move-snap.js';
import type { MoveAxis, MoveEdges } from './slide-move-snap.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { readSlideGuides, slideGuideActions, slideGuideLabel, slideGuidePaint } from './slide-guide-controls.js';

type Size = { width: number; height: number };
type Command = (mutation: SlideCommand) => void;
type MovePointer = Pick<PointerEvent, 'clientX' | 'clientY' | 'altKey' | 'ctrlKey' | 'shiftKey'>;
const moveThreshold = 4;

function projectedShape(shape: Fields): MoveEdges {
  const bounds = slideShapeBounds(shape);
  const angle = numeric(shape.rotation) * Math.PI / 180;
  const width = bounds.width * Math.abs(Math.cos(angle)) + bounds.height * Math.abs(Math.sin(angle));
  const height = bounds.width * Math.abs(Math.sin(angle)) + bounds.height * Math.abs(Math.cos(angle));
  const x = bounds.x + (bounds.width - width) / 2;
  const y = bounds.y + (bounds.height - height) / 2;
  return { x: [x, x + width / 2, x + width], y: [y, y + height / 2, y + height] };
}

function canPositionOnSlide(shape: Fields): boolean {
  const locks = object(shape.locks);
  if (shape.hidden || locks.noSelect) return false;
  const { width, height } = slideShapeBounds(shape);
  return isSlideLineShape(shape) ? width > 0 || height > 0 : width > 0 && height > 0;
}

function canMoveOnSlide(shape: Fields): boolean {
  return canPositionOnSlide(shape) && !object(shape.locks).noMove
    && !(shape.type === 'connector' && (shape.startConnection || shape.endConnection));
}

export function mountSlideKeyboardNudge(signal: AbortSignal, commit: Command) {
  type Projection = { surface: HTMLElement; size: Size; moving: Set<HTMLElement> };
  type Nudge = { slideId: string; ids: string[]; keys: Set<string>; dx: number; dy: number; projection?: Projection };
  let nudge: Nudge | undefined;
  const frame = previewFrame(signal);
  const listeners = { capture: true, signal };
  const clear = (projection: Projection | undefined) => {
    if (!projection) return;
    for (const item of projection.moving) item.style.translate = '';
    previewFollowingSlideConnectors(projection.surface);
  };
  function finish(save = true): void {
    if (!nudge) return;
    const { slideId, ids, dx, dy, projection } = nudge;
    nudge = undefined;
    frame.cancel();
    clear(projection);
    if (save && (dx || dy)) commit({ kind: 'presentation.nudgeShapes', slideId, shapeIds: ids, dx, dy });
  }
  function paint(): void {
    const projection = nudge?.projection;
    if (!nudge || !projection?.surface.isConnected) return;
    const { surface, size, moving } = projection;
    const paper = surface.getBoundingClientRect();
    if (!paper.width || !paper.height) return;
    for (const item of moving) {
      const basis = slidePointerCoordinates(item.parentElement, surface);
      const offset = new DOMPoint(nudge.dx * paper.width / size.width, nudge.dy * paper.height / size.height, 0, 0)
        .matrixTransform(basis);
      item.style.translate = `${offset.x}px ${offset.y}px`;
    }
    previewFollowingSlideConnectors(surface, moving);
  }
  function project(surface: HTMLElement, slide: Fields, size: Size): void {
    if (!nudge || nudge.slideId !== slide.id || nudge.projection?.surface === surface) return;
    clear(nudge.projection);
    const items = records(slide.elements);
    const ids = new Set(slideSelectionRoots(items, nudge.ids));
    const models = new Map(slideTargets(items).map(item => [stringValue(item.shape.id), item.shape]));
    const moving = new Set([...surface.querySelectorAll<HTMLElement>('[data-slide-shape]')].filter(item => {
      const id = item.dataset.slideShape;
      if (id === undefined) return false;
      const shape = models.get(id);
      return ids.has(id) && shape && canPositionOnSlide(shape) && !object(shape.locks).noMove;
    }));
    nudge.projection = { surface, size, moving };
    frame.schedule(paint);
  }
  window.addEventListener('keyup', event => {
    if (nudge?.keys.delete(event.code || event.key) && !nudge.keys.size) finish();
  }, listeners);
  window.addEventListener('keydown', event => {
    if (!nudge || ['Control', 'Alt', 'Shift', 'Meta'].includes(event.key)) return;
    if (event.key === 'Escape' && event.target instanceof Node && nudge.projection?.surface.contains(event.target)) {
      finish(false);
      event.preventDefault();
      event.stopImmediatePropagation();
    } else if (!/^Arrow(?:Left|Right|Up|Down)$/u.test(event.key) || event.ctrlKey || event.altKey || event.metaKey
      || event.isComposing || event.target instanceof Element
        && event.target.closest('input, textarea, select, button, a, [contenteditable=true], [data-slide-inline-editor]')) finish();
  }, listeners);
  window.addEventListener('pointerdown', () => finish(), listeners);
  window.addEventListener('blur', () => finish(), { signal });
  signal.addEventListener('abort', () => finish(false), { once: true });
  return {
    finish,
    project,
    move(event: KeyboardEvent, surface: HTMLElement, slide: Fields, size: Size, ids: string[], dx: number, dy: number): void {
      if (nudge && (nudge.slideId !== slide.id || ids.length !== nudge.ids.length || ids.some((id, i) => id !== nudge?.ids[i]))) finish();
      if (!nudge) {
        if (event.repeat) return;
        nudge = { slideId: stringValue(slide.id), ids, keys: new Set<string>(), dx: 0, dy: 0 };
      }
      nudge.keys.add(event.code || event.key);
      nudge.dx += dx;
      nudge.dy += dy;
      project(surface, slide, size);
      frame.schedule(paint);
    },
  };
}

export function mountSlideMove(node: HTMLElement, surface: HTMLElement, slide: Fields, shape: Fields, size: Size,
  settings: Fields, signal: AbortSignal, selection: () => readonly string[], select: (ids: string[]) => void,
  blocked: () => boolean, pageChoice: () => number, geometryChanged: () => void, commit: Command): void {
  if (!canPositionOnSlide(shape)) return;
  const id = stringValue(shape.id);
  if (!isSlideLineShape(shape)) {
    const namespace = 'http://www.w3.org/2000/svg';
    const border = document.createElementNS(namespace, 'svg');
    border.classList.add('office-slide-move-border');
    border.setAttribute('aria-hidden', 'true');
    border.setAttribute('viewBox', '0 0 100 100');
    border.setAttribute('preserveAspectRatio', 'none');
    const area = document.createElementNS(namespace, 'rect');
    area.setAttribute('width', '100');
    area.setAttribute('height', '100');
    area.setAttribute('vector-effect', 'non-scaling-stroke');
    border.append(area);
    node.append(border);
  }
  node.addEventListener('pointerdown', start => {
    if (blocked() || start.button !== 0 || start.metaKey || start.altKey || (!start.ctrlKey && !canMoveOnSlide(shape))
      || !(start.target instanceof Element) || start.target.closest('button, input, textarea, video, audio, [data-word-math-slot]')) return;
    const selected = selection();
    const hit = start.target.closest<HTMLElement>('[data-slide-shape]');
    if (!hit) return;
    if (hit === node && shape.type === 'table' && start.target.closest('[data-slide-cell]')) return;
    const owner = hit.closest<HTMLElement>('[data-slide-shape].office-active-object') ?? slideGroupTarget(hit);
    if (owner !== node) return;
    const page = surface.getBoundingClientRect();
    if (!page.width || !page.height) return;
    const paperWidth = surface.offsetWidth;
    const viewport = surface.closest<HTMLElement>('.document-body');
    const stack = surface.closest<HTMLElement>('[data-slide-pages]');
    const pageMode = stack?.dataset.slidePageMode;
    const origin = pageChoice();
    const valid = () => node.isConnected && pageChoice() === origin && pageMode === stack?.dataset.slidePageMode
      && surface.offsetWidth === paperWidth && !blocked() && !viewport?.closest('[hidden], [inert]');
    start.preventDefault();
    start.stopPropagation();
    if (node.tabIndex >= 0) node.focus({ preventScroll: true });

    let gesture: ReturnType<typeof begin> | undefined;
    let pointer: MovePointer = start;
    const cancel = trackPointer(start, signal, (event, preview) => {
      if (!valid()) { cancel?.(); return }
      pointer = event;
      if (!gesture && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) >= moveThreshold) {
        gesture = begin();
        if (gesture) {
          if (start.isTrusted) node.setPointerCapture(start.pointerId);
          if (!selected.includes(id)) select([id]);
        }
      }
      gesture?.move(event, preview);
    }, event => {
      if (!gesture) return;
      if (node.hasPointerCapture(start.pointerId)) node.releasePointerCapture(start.pointerId);
      suppressSlideGestureClick(start.pointerId);
      gesture.finish(valid() ? event : undefined);
    }, undefined, (event, preview) => {
      if (!['Alt', 'Control', 'Shift'].includes(event.key) || !gesture || !valid()) return;
      const { clientX, clientY } = pointer;
      pointer = { clientX, clientY, shiftKey: event.shiftKey, ctrlKey: event.ctrlKey, altKey: event.altKey };
      gesture.move(pointer, preview);
    });
    function begin() {
      const items = records(slide.elements);
      const ids = new Set(slideSelectionRoots(items, selected.includes(id) ? selected : [id]));
      const shapes = new Map(slideTargets(items).map(item => [stringValue(item.shape.id), item.shape]));
      const elements = [...surface.querySelectorAll<HTMLElement>('[data-slide-shape]')];
      function anchors(item: HTMLElement, model: Fields): MoveEdges {
        if (item.parentElement === surface) return projectedShape(model);
        const rect = item.getBoundingClientRect();
        const x = (rect.left - page.left) / page.width * size.width;
        const y = (rect.top - page.top) / page.height * size.height;
        const w = rect.width / page.width * size.width;
        const h = rect.height / page.height * size.height;
        return { x: [x, x + w / 2, x + w], y: [y, y + h / 2, y + h] };
      }
      type MovingShape = {
        item: HTMLElement; key: string; edges: MoveEdges; basis: ReturnType<typeof slidePointerCoordinates>;
        movable: boolean; translate: string; ghost: HTMLElement | undefined;
      };
      const moving = elements.flatMap<MovingShape>(item => {
        const key = item.dataset.slideShape;
        if (key === undefined) return [];
        const model = shapes.get(key);
        if (!model || !ids.has(key) || !canPositionOnSlide(model)) return [];
        return [{ item, key, edges: anchors(item, model), basis: slidePointerCoordinates(item.parentElement, surface),
          movable: canMoveOnSlide(model), translate: item.style.translate, ghost: undefined }];
      });
      if (!moving.length) return;
      const movable = moving.filter(item => item.movable);
      const movingNodes = new Set(movable.map(item => item.item));
      const siblings = new Set(moving.map(({ item }) => item.parentElement));
      const peers = elements.flatMap(item => {
        if (item.dataset.slideShape === undefined) return [];
        const model = shapes.get(item.dataset.slideShape);
        return siblings.has(item.parentElement) && model && item.getClientRects().length
          && ![...movingNodes].some(node => node.contains(item) || item.contains(node))
          ? [anchors(item, model)] : [];
      });
      const scale = { x: size.width / page.width, y: size.height / page.height };
      const lines = { x: element('div', 'office-slide-guide office-slide-smart-guide'),
        y: element('div', 'office-slide-guide office-slide-smart-guide') };
      lines.x.dataset.orientation = 'vertical';
      lines.y.dataset.orientation = 'horizontal';
      const gaps = { x: spacingGuides('x'), y: spacingGuides('y') };
      function spacingGuides(axis: MoveAxis) {
        return [0, 1].map(() => {
          const arrow = element('div', 'office-slide-spacing-guide');
          arrow.dataset.axis = axis;
          const label = element('span');
          arrow.append(label);
          return { arrow, label };
        });
      }
      const fixed = settings.showGuides === true ? records(settings.guides) : [];
      const fixedAt = { x: fixed.filter(line => line.orientation === 'vertical').map(line => numeric(line.position)),
        y: fixed.filter(line => line.orientation === 'horizontal').map(line => numeric(line.position)) };
      const limits = { x: size.width, y: size.height };
      const spacing = object(settings.gridSpacing);
      function layout(members: typeof moving) {
        const edges = (axis: MoveAxis): MoveEdges[MoveAxis] => {
          const a = Math.min(...members.map(item => item.edges[axis][0]));
          const b = Math.max(...members.map(item => item.edges[axis][2]));
          return [a, (a + b) / 2, b];
        };
        const selectedEdges: MoveEdges = { x: edges('x'), y: edges('y') };
        const primary = members.length > 1 ? members.find(item => item.key === selected.at(-1))?.edges : undefined;
        const snap = slideMoveSnapping({ moving: selectedEdges, ...optionalField('primary', primary), peers, size: limits, scale, references: fixedAt,
          smart: settings.snapToObjects === true,
          ...optionalField('grid', settings.snapToGrid === true ? { x: numeric(spacing.width), y: numeric(spacing.height) } : undefined) });
        return { selectedEdges, snap };
      }
      const copyLayout = layout(moving);
      const moveLayout = movable.length && movable.length !== moving.length ? layout(movable) : copyLayout;
      const readout = slideGestureReadout(surface);
      const axisGuide = element('div', 'office-slide-guide office-slide-move-axis');
      const scroll = viewport && slideEdgeScroll(viewport, pageMode === 'continuous' ? surface.parentElement ?? surface : undefined);
      const points = new Intl.NumberFormat(undefined, { maximumFractionDigits: 1 });
      let previous = { point: { x: 0, y: 0 }, offset: { x: 0, y: 0 } };
      let segment: typeof previous & { constrained: boolean; axis?: MoveAxis } = { ...previous, constrained: start.shiftKey };
      const displacement = (event: MovePointer) => {
        const { selectedEdges, snap } = event.ctrlKey ? copyLayout : moveLayout;
        const paper = surface.getBoundingClientRect();
        const point = {
          x: event.clientX - start.clientX - paper.left + page.left,
          y: event.clientY - start.clientY - paper.top + page.top,
        };
        if (event.shiftKey !== segment.constrained) segment = { ...previous, constrained: event.shiftKey };
        const delta = { x: point.x - segment.point.x, y: point.y - segment.point.y };
        if (segment.constrained && !segment.axis && Math.hypot(delta.x, delta.y) >= moveThreshold) {
          segment.axis = Math.abs(delta.x) >= Math.abs(delta.y) ? 'x' : 'y';
        }
        const movingAlong = (axis: MoveAxis) => delta[axis] !== 0 && (!segment.constrained || segment.axis === axis);
        const raw = (axis: MoveAxis) => segment.offset[axis] + (movingAlong(axis) ? delta[axis] * scale[axis] : 0);
        const view = viewport?.getBoundingClientRect() ?? paper;
        const visible = new Set(peers.filter(peer =>
          paper.left + peer.x[2] / scale.x >= view.left && paper.left + peer.x[0] / scale.x <= view.right
          && paper.top + peer.y[2] / scale.y >= view.top && paper.top + peer.y[0] / scale.y <= view.bottom));
        const x = snap('x', raw('x'), raw('y'), !event.altKey && movingAlong('x'), visible);
        const y = snap('y', raw('y'), x.value, !event.altKey && movingAlong('y'), visible);
        const crossBand = x.neighbors && spacingBand('x', selectedEdges, y.value, x.neighbors);
        const resolvedX = crossBand && crossBand[1] <= crossBand[0] ? snap('x', raw('x'), y.value, !event.altKey, visible) : x;
        const offset = { x: resolvedX.value, y: y.value };
        previous = { point, offset };
        return { offset, guides: { x: resolvedX, y }, axis: segment.axis, selectedEdges };
      };
      const positions = { x: ['left', 'width'], y: ['top', 'height'] } as const;
      const percent = (value: number, axis: MoveAxis) => value / limits[axis] * 100 + '%';
      function paint(event: MovePointer, preview: PointerPreview, planned?: ReturnType<typeof displacement>): void {
        if (!valid()) { cancel?.(); return }
        const scrolled = scroll?.(event);
        const copying = event.ctrlKey;
        if (!copying && !movable.length) { clearPreview(); return }
        const { offset, guides, axis, selectedEdges } = (!scrolled && planned) || displacement(event);
        for (const key of ['x', 'y'] as const) {
          const match = guides[key];
          const cross = perpendicular(key);
          const [along, length] = positions[key], [across, depth] = positions[cross];
          const overlays = gaps[key];
          if (match.gaps && match.neighbors) {
            const [start, end] = spacingBand(key, selectedEdges, offset[cross], match.neighbors);
            const position = (start + end) / 2;
            for (const [index, { arrow, label }] of overlays.entries()) {
              const [a, b] = itemAt(match.gaps, index);
              arrow.style[along] = percent(a, key);
              arrow.style[across] = percent(position, cross);
              arrow.style[length] = percent(b - a, key);
              arrow.dataset.slideSnapDistance = String(Math.round(b - a));
              label.textContent = points.format((b - a) / 12_700) + ' pt';
              if (!arrow.isConnected) surface.append(arrow);
            }
          } else for (const { arrow } of overlays) arrow.remove();
          const line = lines[key];
          if (match.at === undefined || !match.source) { line.remove(); continue }
          const low = selectedEdges[cross][0] + offset[cross];
          const high = selectedEdges[cross][2] + offset[cross];
          const edge = match.peer?.[cross];
          const extent = edge ? [Math.min(low, edge[0]), Math.max(high, edge[2])]
            : match.source === 'grid' ? [low, high] : [Math.min(0, low), Math.max(limits[cross], high)];
          line.style[along] = percent(match.at, key);
          line.style[across] = percent(itemAt(extent, 0), cross);
          line.style[depth] = percent(itemAt(extent, 1) - itemAt(extent, 0), cross);
          line.dataset.slideSnap = match.source;
          const guide = match.source === 'reference' ? fixed.find(item =>
            item.orientation === (key === 'x' ? 'vertical' : 'horizontal') && numeric(item.position) === match.at) : undefined;
          if (guide) line.style.setProperty('--slide-guide-paint', slideGuidePaint(guide));
          else line.style.removeProperty('--slide-guide-paint');
          if (!line.isConnected) surface.append(line);
        }
        if (axis) {
          const fixedAxis = axis === 'x' ? 'y' : 'x';
          const position = (selectedEdges[fixedAxis][1] + offset[fixedAxis]) / limits[fixedAxis] * 100 + '%';
          axisGuide.dataset.orientation = fixedAxis === 'x' ? 'vertical' : 'horizontal';
          axisGuide.style.left = fixedAxis === 'x' ? position : '';
          axisGuide.style.top = fixedAxis === 'y' ? position : '';
          if (!axisGuide.isConnected) surface.append(axisGuide);
        } else axisGuide.remove();
        surface.toggleAttribute('data-slide-copy-drag', copying);
        if (copying) previewFollowingSlideConnectors(surface);
        for (const member of moving) {
          if (copying) {
            member.item.style.translate = member.translate;
            member.ghost ??= slideCopyGhost(member.item);
          } else {
            member.ghost?.remove();
            member.ghost = undefined;
            if (!member.movable) continue;
          }
          const target = member.ghost ?? member.item;
          const projected = new DOMPoint(offset.x / scale.x, offset.y / scale.y, 0, 0).matrixTransform(member.basis);
          const translation = projected.x + 'px ' + projected.y + 'px';
          if (target.style.translate !== translation) target.style.translate = translation;
        }
        if (!copying) previewFollowingSlideConnectors(surface, movingNodes);
        geometryChanged();
        const left = points.format((selectedEdges.x[0] + offset.x) / 12_700);
        const top = points.format((selectedEdges.y[0] + offset.y) / 12_700);
        readout.show('X ' + left + ' · Y ' + top + ' pt', event, false, copying);
        if (scrolled) preview(() => paint(event, preview));
      }
      function clearPreview(): void {
        readout.remove();
        axisGuide.remove();
        surface.removeAttribute('data-slide-copy-drag');
        for (const member of moving) {
          member.item.style.translate = member.translate;
          member.ghost?.remove();
          member.ghost = undefined;
        }
        previewFollowingSlideConnectors(surface);
        lines.x.remove();
        lines.y.remove();
        for (const { arrow } of [...gaps.x, ...gaps.y]) arrow.remove();
        geometryChanged();
      }
      return {
        move(event: MovePointer, preview: PointerPreview) {
          const planned = displacement(event);
          preview(() => paint(event, preview, planned));
        },
        finish(event?: PointerEvent) {
          clearPreview();
          if (!event) return;
          const { x, y } = displacement(event).offset;
          const copying = event.ctrlKey;
          const members = copying ? moving : movable;
          if (members.length && (copying || x || y)) commit({ kind: copying ? 'presentation.duplicateShapes' : 'presentation.nudgeShapes',
            slideId: stringValue(slide.id), shapeIds: members.map(item => item.key), dx: x, dy: y });
        },
      };
    }
  }, { signal });
}

function slideCopyGhost(source: HTMLElement): HTMLElement {
  const ghost = source.ownerDocument.importNode(source, true);
  const canvases = [...ghost.querySelectorAll('canvas')];
  for (const [index, original] of [...source.querySelectorAll('canvas')].entries()) {
    if (original.width && original.height) canvases[index]?.getContext('2d')?.drawImage(original, 0, 0);
  }
  for (const node of [ghost, ...ghost.querySelectorAll('[id], [data-slide-shape], [data-slide-text-object]')]) {
    for (const attribute of ['id', 'data-slide-shape', 'data-slide-text-object', 'data-slide-primary', 'data-slide-hover']) {
      node.removeAttribute(attribute);
    }
    node.classList.remove('office-active-object');
  }
  ghost.classList.add('office-slide-copy-ghost');
  ghost.setAttribute('aria-hidden', 'true');
  ghost.inert = true;
  source.parentElement?.append(ghost);
  return ghost;
}

export function mountSlideRotate(app: Workbench, node: HTMLElement, surface: HTMLElement, shape: Fields, signal: AbortSignal,
  axisRatio: number, paint: (rotation: number) => void, commit: (rotation: number) => Promise<void>): void {
  const { width, height } = slideShapeBounds(shape);
  if (object(shape.locks).noRot || !width || !height) return;
  const rotation = numeric(shape.rotation);
  let pending = false;
  const handle = button(officeLabel(app, ['拖动旋转对象', 'Drag to rotate object']), () => {}, 'rotate-cw', 'office-slide-rotate-handle');
  handle.tabIndex = -1;
  handle.title = officeLabel(app, ['拖动旋转，Shift 每 15° 吸附', 'Drag to rotate. Hold Shift to snap in 15° steps.']);
  const syncHandle = () => {
    if (!handle.offsetWidth) return;
    const local = slidePointerCoordinates(node, surface);
    const screen = local.inverse();
    const length = Math.hypot(screen.a, screen.b);
    if (!length) return;
    const sign = screen.a * screen.d - screen.b * screen.c < 0 ? -1 : 1;
    const outward = { x: screen.b * sign / length, y: -screen.a * sign / length };
    const offset = new DOMPoint(outward.x * 22, outward.y * 22, 0, 0).matrixTransform(local);
    handle.style.left = `calc(50% + ${offset.x}px)`;
    handle.style.top = offset.y + 'px';
    handle.style.transform = local.toString();
    handle.style.setProperty('--slide-rotation-stem-angle', Math.atan2(-outward.y, -outward.x) + 'rad');
  };
  handle.addEventListener('pointerdown', start => {
    if (pending || start.button !== 0) return;
    start.preventDefault();
    start.stopPropagation();
    const basis = slidePointerCoordinates(node.parentElement, surface);
    const heading = (event: PointerEvent) => {
      const rect = node.getBoundingClientRect();
      const point = new DOMPoint(event.clientX - rect.left - rect.width / 2,
        event.clientY - rect.top - rect.height / 2, 0, 0).matrixTransform(basis);
      return Math.atan2(point.y * axisRatio, point.x);
    };
    let previous = heading(start);
    let raw = rotation > 180 ? rotation - 360 : rotation;
    const angle = (event: PointerEvent): number => {
      const next = heading(event);
      const difference = next - previous;
      raw += Math.atan2(Math.sin(difference), Math.cos(difference)) * 180 / Math.PI;
      previous = next;
      const step = event.shiftKey ? 150 : 1;
      return Math.round(raw * 10 / step) * step;
    };
    let moved = false;
    const labels = new Intl.NumberFormat(undefined, { maximumFractionDigits: 1 });
    const readout = slideGestureReadout(surface);
    trackPointer(start, signal, (event, preview) => {
      if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
      if (!moved && start.isTrusted) handle.setPointerCapture(start.pointerId);
      moved = true;
      const tenths = angle(event);
      preview(() => {
        paint(tenths / 10);
        syncHandle();
        readout.show(labels.format(tenths / 10) + '°', event);
      });
    }, event => {
      if (handle.hasPointerCapture(start.pointerId)) handle.releasePointerCapture(start.pointerId);
      readout.remove();
      if (!moved) return;
      if (!event) { paint(rotation); syncHandle(); return }
      const tenths = angle(event);
      const final = ((tenths % 3600 + 3600) % 3600) / 10;
      paint(final);
      syncHandle();
      if (final === rotation) return;
      pending = true;
      app.act(async () => {
        try { await commit(final) }
        finally {
          pending = false;
          if (!signal.aborted) { paint(rotation); syncHandle() }
        }
      });
    });
  }, { signal });
  node.append(handle);
  const observer = new ResizeObserver(syncHandle);
  observer.observe(handle);
  observer.observe(node);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
}

export function mountSlideGrid(surface: HTMLElement, view: Fields, size: Size, signal: AbortSignal): void {
  const spacing = object(view.gridSpacing);
  const fractions = [(numeric(spacing.width) || 76_200) / size.width, (numeric(spacing.height) || 76_200) / size.height];
  const grid = element('div', 'office-slide-grid');
  grid.setAttribute('aria-hidden', 'true');
  function paint(width: number, height: number): void {
    const dimensions = [width, height];
    grid.style.backgroundSize = fractions.map((fraction, axis) => {
      const pixels = fraction * itemAt(dimensions, axis);
      const step = pixels > 0 ? Math.max(1, Math.ceil(7 / pixels)) : 1;
      return fraction * step * 100 + '%';
    }).join(' ');
  }
  paint(surface.clientWidth, surface.clientHeight);
  surface.append(grid);
  const observer = new ResizeObserver(([entry]) => {
    if (entry) paint(entry.contentRect.width, entry.contentRect.height);
  });
  observer.observe(surface);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
}

export function mountSlideGuides(app: Workbench, surface: HTMLElement, view: Fields, size: Size, signal?: AbortSignal,
  commit?: Command, follow?: () => Fields | undefined): void {
  if (view.showGuides !== true) return;
  const guides = readSlideGuides(view.guides ?? []);
  for (const [index, guide] of guides.entries()) {
    const horizontal = guide.orientation === 'horizontal';
    const limit = horizontal ? size.height : size.width;
    const current = numeric(guide.position);
    if (current < 0 || current > limit) continue;
    const locked = guide.locked === true;
    const line = element(commit && !locked ? 'button' : 'div', 'office-slide-guide');
    line.dataset.orientation = horizontal ? 'horizontal' : 'vertical';
    line.dataset.slideGuideIndex = String(index);
    const color = slideGuidePaint(guide);
    if (color) {
      line.style.setProperty('--slide-guide-paint', color);
      line.dataset.slideGuideColor = 'authored';
    }
    if (guide.id !== undefined) line.dataset.slideGuideId = stringValue(guide.id);
    if (locked) {
      line.dataset.slideGuideLocked = '';
      line.setAttribute('role', 'img');
      line.setAttribute('aria-label', slideGuideLabel(app, guide) + ' · ' + officeLabel(app, ['已锁定', 'Locked']));
    }
    const paint = (value: number) => { line.style[horizontal ? 'top' : 'left'] = value / limit * 100 + '%' };
    paint(current);
    surface.append(line);
    if (!(line instanceof HTMLButtonElement) || !signal || !commit) continue;
    line.type = 'button';
    line.classList.add('office-slide-guide-drag');
    line.setAttribute('aria-label', officeLabel(app, horizontal ? ['拖动水平参考线', 'Drag horizontal guide'] : ['拖动垂直参考线', 'Drag vertical guide']));
    const step = 12_700 / 8;
    const clamp = (value: number) => Math.min(Math.floor(limit / step), Math.max(0, Math.round(value / step))) * step;
    const positionText = (position: number) => (horizontal ? 'Y ' : 'X ') + position / 12_700 + ' pt';
    line.setAttribute('aria-description', positionText(current));
    const update = (next: typeof guides) => commit({ kind: 'presentation.setViewProperties', ...view, guides: next });
    // Native guide coordinates use eighths of a point. Match edges and centres
    // at that resolution, counting a group only once, at its outer bounds.
    const followers = () => {
      const slide = follow?.();
      const ids = records(slide?.elements).filter(shape => canMoveOnSlide(shape)
        && projectedShape(shape)[horizontal ? 'y' : 'x'].some(point => Math.abs(point - current) <= step / 2))
        .map(shape => stringValue(shape.id));
      return { slideId: stringValue(slide?.id), ids };
    };
    const apply = (position: number, moving = followers()) => {
      if (position === current) return;
      const next = guides.map((item, i) => i === index ? { ...item, position } : item);
      if (!moving.ids.length) return update(next);
      const delta = Math.round(position - current);
      commit({ kind: 'document.batch', commands: [
        { kind: 'presentation.setViewProperties', ...view, guides: next },
        { kind: 'presentation.nudgeShapes', slideId: moving.slideId, shapeIds: moving.ids,
          dx: horizontal ? 0 : delta, dy: horizontal ? delta : 0 },
      ] });
    };
    line.addEventListener('contextmenu', event => {
      event.preventDefault();
      event.stopPropagation();
      const anchor = event.clientX || event.clientY ? cursor(event) : line;
      app.popups.menu(anchor, slideGuideActions(app, anchor, guides, index, limit, update), { caption: slideGuideLabel(app, guide) });
    }, { signal });
    line.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.stopPropagation();
      start.preventDefault();
      line.focus({ preventScroll: true });
      const axis = horizontal ? 'clientY' : 'clientX';
      const leading = horizontal ? 'top' : 'left';
      const length = horizontal ? 'height' : 'width';
      const initial = surface.getBoundingClientRect();
      const grip = start[axis] - initial[leading] - current / limit * initial[length];
      const moving = followers();
      const nodes = new Set([...surface.querySelectorAll<HTMLElement>('[data-slide-shape]')]
        .filter(node => node.dataset.slideShape !== undefined && moving.ids.includes(node.dataset.slideShape)));
      const position = (event: PointerEvent) => {
        const rect = surface.getBoundingClientRect();
        return rect[length] ? clamp((event[axis] - rect[leading] - grip) / rect[length] * limit) : current;
      };
      const readout = slideGestureReadout(surface);
      let dragging = false;
      trackPointer(start, signal, (event, preview) => {
        if (!dragging && Math.abs(event[axis] - start[axis]) < moveThreshold) return;
        if (!dragging && start.isTrusted) line.setPointerCapture(start.pointerId);
        dragging = true;
        preview(() => {
          const next = position(event);
          paint(next);
          if (nodes.size) {
            const offset = (next - current) / limit * 100;
            for (const node of nodes) {
              const span = horizontal ? node.offsetHeight : node.offsetWidth;
              if (!span) continue;
              const pixels = offset * (horizontal ? surface.clientHeight : surface.clientWidth) / 100;
              node.style.translate = horizontal ? '0 ' + pixels + 'px' : pixels + 'px 0';
            }
            previewFollowingSlideConnectors(surface, nodes);
          }
          readout.show(positionText(next), event);
        });
      }, event => {
        if (line.hasPointerCapture(start.pointerId)) line.releasePointerCapture(start.pointerId);
        readout.remove();
        paint(current);
        for (const node of nodes) node.style.translate = '';
        if (nodes.size) previewFollowingSlideConnectors(surface);
        if (dragging && event) apply(position(event), moving);
      });
    }, { signal });
    line.addEventListener('click', event => event.stopPropagation(), { signal });
    line.addEventListener('keydown', event => {
      const steps: Record<string, number> = horizontal ? { ArrowUp: -1, ArrowDown: 1 } : { ArrowLeft: -1, ArrowRight: 1 };
      const step = steps[event.key];
      if (!step) return;
      event.preventDefault();
      event.stopPropagation();
      apply(clamp(current + step * (event.shiftKey ? 127_000 : 12_700)));
    }, { signal });
  }
}
