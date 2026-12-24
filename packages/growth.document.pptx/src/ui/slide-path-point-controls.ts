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
import { isSlideGeometrySource } from './slide-geometry-source.js';
import { canDeleteDrawingPathPoint, drawingPathControls, drawingPathPointMode, editDrawingCustomPath,
  resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry-core';
import type { DrawingGeometrySource, DrawingPathEdit } from '@mokrew/document/drawing/shape-geometry-core';
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, object } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideShapeBounds } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Projection = Extract<ReturnType<typeof resolveDrawingShapeGeometry>, { paths: unknown }>;
type Path = Projection['paths'][number];
type Point = NonNullable<Path['points']>[number];
type Address = { path: number; step: number };
export type SlidePathFocus = Address & { control?: { step: number; point: number }; restore?: boolean };
type PathOptions = {
  selection?: SlidePathFocus;
  remember: (selection: SlidePathFocus) => void;
  commit: (change: DrawingPathEdit) => Promise<void>;
};
type Control = { path: Path; point: Point; button: HTMLButtonElement };
const shapePoints = new Set(['moveTo', 'lnTo', 'quadBezTo', 'cubicBezTo']);
const splittable = new Set(['lnTo', 'quadBezTo', 'cubicBezTo']);
const key = (path: number, step: number, point: number) => [path, step, point].join(':');
const svg = <T extends keyof SVGElementTagNameMap>(name: T) => document.createElementNS('http://www.w3.org/2000/svg', name);

function nativePoint(point: Point) {
  return { x: point.nativeX, y: point.nativeY };
}

function sampleSegment(points: DOMPoint[], at: number): DOMPoint {
  let row = points;
  for (let length = row.length; length > 1; length--) {
    row = row.slice(1).map((end, index) => new DOMPoint(
      itemAt(row, index).x * (1 - at) + end.x * at,
      itemAt(row, index).y * (1 - at) + end.y * at,
    ));
  }
  return itemAt(row, 0);
}

export function mountSlidePathPoints(app: Workbench, node: HTMLElement, vector: SVGSVGElement, shape: Fields,
  signal: AbortSignal, options: PathOptions): void {
  const { width, height } = slideShapeBounds(shape);
  const source = shape.geometry;
  if (!isSlideGeometrySource(source)) return;
  const model = source;
  if (!(width > 0 && height > 0 && model.kind === 'custom' && model.source) || object(shape.locks).noEditPoints === true
    || node.querySelector(':scope > .office-slide-path-points')) return;
  const resolved = resolveDrawingShapeGeometry(model, width, height);
  if (!('paths' in resolved)) return;
  const original: Projection = resolved;
  let current: Projection = original;
  const local = (caption: Caption) => officeLabel(app, caption);
  const artwork = [...vector.querySelectorAll<SVGPathElement>(':scope > path')];
  const controls = element('div', 'office-slide-path-points');
  const linkage = svg('svg');
  linkage.classList.add('office-slide-path-tangents');
  linkage.setAttribute('viewBox', '0 0 ' + width + ' ' + height);
  linkage.setAttribute('aria-hidden', 'true');
  controls.append(linkage);
  const buttons = new Map<string, Control>();
  let selection: Address | undefined;

  const forPoint = (path: Path, step: number, point?: number) =>
    path.points?.find(value => value.step === step && (point === undefined ? !value.control : value.point === point));
  const position = (point: Point, element: HTMLElement) => {
    element.style.left = point.x / width * 100 + '%';
    element.style.top = point.y / height * 100 + '%';
  };
  const linkageFor = (path: Path, vertex: Point) => drawingPathControls(path.commands, vertex.step)
    .flatMap(address => forPoint(path, address.step, address.point) ?? []);
  const nearbyAnchor = (path: Path, point: Point) => {
    if (!point.control) return point.step;
    const already = selection?.path === path.index && drawingPathControls(path.commands, selection.step)
      .some(value => value.step === point.step && value.point === point.point);
    return already && selection ? selection.step : point.point === 0 ? point.step - 1 : point.step;
  };

  function paintSelection(): void {
    const path = current.paths.find(path => path.index === selection?.path);
    const vertex = path && selection && forPoint(path, selection.step);
    const selected = vertex && path ? key(path.index, vertex.step, vertex.point) : undefined;
    const mapping = vector.getScreenCTM();
    const screen = (point: Point) => mapping && new DOMPoint(point.x, point.y).matrixTransform(mapping);
    const chosen = vertex && screen(vertex);
    const visible: DOMPoint[] = chosen ? [chosen] : [];
    const lines: SVGLineElement[] = [];
    const available = new Set<string>();
    if (path && vertex) for (const tangent of linkageFor(path, vertex)) {
      const at = screen(tangent);
      if (at && visible.some(other => Math.hypot(at.x - other.x, at.y - other.y) < 11)) continue;
      if (at) visible.push(at);
      available.add(key(path.index, tangent.step, tangent.point));
      const line = svg('line');
      for (const [name, value] of [['x1', vertex.x], ['y1', vertex.y], ['x2', tangent.x], ['y2', tangent.y]] as const)
        line.setAttribute(name, String(value));
      line.setAttribute('vector-effect', 'non-scaling-stroke');
      lines.push(line);
    }
    linkage.replaceChildren(...lines);
    for (const [id, target] of buttons) {
      target.button.hidden = target.point.control && !available.has(id);
      if (!target.point.control) target.button.setAttribute('aria-pressed', String(id === selected));
    }
  }

  function paint(geometry: DrawingGeometrySource, updateHandles = true): void {
    const resolved = resolveDrawingShapeGeometry(geometry, width, height);
    if (!('paths' in resolved)) return;
    artwork.forEach((element, index) => element.setAttribute('d', resolved.paths[index]?.d ?? ''));
    if (!updateHandles) return;
    current = resolved;
    for (const path of resolved.paths) for (const point of path.points ?? []) {
      const button = buttons.get(key(path.index, point.step, point.point))?.button;
      if (button) position(point, button);
    }
    paintSelection();
  }

  function select(path: Path, step: number, restore = false): void {
    selection = { path: path.index, step };
    options.remember({ ...selection, restore });
    paintSelection();
  }

  function submit(change: DrawingPathEdit, target: SlidePathFocus, topology = false): void {
    const result = editDrawingCustomPath(model, width, height, change);
    if (!result) return;
    paint(result, !topology);
    options.remember(target);
    app.act(async () => {
      try { await options.commit(change) }
      catch (error) {
        if (!signal.aborted) paint(model);
        throw error;
      }
    });
  }

  function pointMenu(event: MouseEvent, path: Path, point: Point): void {
    if (point.control) return;
    event.preventDefault();
    event.stopPropagation();
    select(path, point.step, true);
    const target = { path: path.index, step: point.step, restore: true };
    const adjacent = path.commands[point.step + 1];
    const modes = splittable.has(point.kind) && adjacent && splittable.has(adjacent.kind);
    const linked = linkageFor(path, point);
    const mode = linked.length === 2 ? drawingPathPointMode(nativePoint(point), nativePoint(itemAt(linked, 0)), nativePoint(itemAt(linked, 1))) : 'corner';
    const location = { x: event.clientX, y: event.clientY, width: 0, height: 0 };
    app.popups.menu(location, [
      ...([
        ['corner', ['角点', 'Corner point']], ['smooth', ['平滑点', 'Smooth point']], ['symmetric', ['对称点', 'Symmetric point']],
      ] as const).map(([candidate, label]) => ({
        label: local(label), disabled: !modes, checked: mode === candidate, checkedRole: 'menuitemradio' as const,
        run: () => submit({ path: target.path, step: target.step, action: 'mode', mode: candidate }, target, true),
      })),
      ...linked.map(tangent => ({
        label: local(tangent.step === point.step ? ['精调入侧手柄', 'Set incoming handle'] : ['精调出侧手柄', 'Set outgoing handle']),
        run: () => app.form(location, [
          { id: 'x', label: local(['路径 X', 'Path X']), value: String(Math.round(tangent.nativeX)), type: 'number' },
          { id: 'y', label: local(['路径 Y', 'Path Y']), value: String(Math.round(tangent.nativeY)), type: 'number' },
        ], values => submit({ action: 'move', path: path.index, step: tangent.step, point: tangent.point,
          x: Number(values.x), y: Number(values.y) }, target)),
      })),
      { label: local(['删除顶点', 'Delete point']), icon: 'trash-2', separated: true,
        disabled: !canDeleteDrawingPathPoint(path.commands, point.step),
        run: () => submit({ path: target.path, step: target.step, action: 'delete' },
          { ...target, step: point.kind === 'moveTo' ? point.step : Math.max(0, point.step - 1) }, true) },
    ]);
  }

  for (const path of original.paths) for (const point of path.points ?? []) {
    if (!shapePoints.has(point.kind)) continue;
    const id = { path: path.index, step: point.step, point: point.point };
    const handle = element('button', 'office-slide-path-point');
    handle.type = 'button';
    handle.dataset.pathPoint = key(id.path, id.step, id.point);
    if (point.control) handle.classList.add('office-slide-bezier-control');
    const label = local(point.control ? ['曲线控制点', 'Curve control point'] : ['路径顶点', 'Path point']);
    handle.setAttribute('aria-label', label + ' ' + [id.path, id.step, id.point].map(value => value + 1).join('.'));
    position(point, handle);
    buttons.set(handle.dataset.pathPoint, { path, point, button: handle });
    controls.append(handle);
    handle.addEventListener('focus', () => select(path, nearbyAnchor(path, point)));
    handle.addEventListener('contextmenu', event => pointMenu(event, path, point), { signal });
    const applyLocation = (position: { x: number; y: number }): DrawingPathEdit => {
      const x = Math.round(position.x * path.width / width), y = Math.round(position.y * path.height / height);
      return { ...id, action: 'move', ...(x === Math.round(point.nativeX) ? {} : { x }),
        ...(y === Math.round(point.nativeY) ? {} : { y }) };
    };
    const focus = (): SlidePathFocus => ({ path: path.index, step: nearbyAnchor(path, point), restore: true,
      ...(point.control ? { control: { step: id.step, point: id.point } } : {}) });
    handle.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      handle.focus({ preventScroll: true });
      const inverse = vector.getScreenCTM()?.inverse();
      if (!inverse) return;
      const offset = new DOMPoint(start.clientX, start.clientY).matrixTransform(inverse);
      const at = (event: PointerEvent) => {
        const position = new DOMPoint(event.clientX, event.clientY).matrixTransform(inverse);
        return applyLocation({ x: point.x + position.x - offset.x, y: point.y + position.y - offset.y });
      };
      let moved = false;
      trackPointer(start, signal, (move, preview) => {
        if (!moved && Math.hypot(move.clientX - start.clientX, move.clientY - start.clientY) < 2) return;
        moved = true;
        preview(() => paint(editDrawingCustomPath(model, width, height, at(move)) ?? model));
      }, finish => {
        if (finish && moved) submit(at(finish), focus());
        else paint(model);
      });
    }, { signal });
    handle.addEventListener('keydown', event => {
      if (event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
      const shift = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[event.key];
      if (!shift) return;
      event.preventDefault();
      event.stopPropagation();
      const multiple = event.shiftKey ? 10 : 1;
      submit(applyLocation({ x: point.x + itemAt(shift, 0) * width / 100 * multiple, y: point.y + itemAt(shift, 1) * height / 100 * multiple }),
        focus());
    }, { signal });
  }

  function nearest(event: MouseEvent): DrawingPathEdit | undefined {
    const matrix = vector.getScreenCTM();
    if (!matrix) return;
    let best = 8;
    let result: DrawingPathEdit | undefined;
    for (const path of original.paths) {
      let start: Point | undefined;
      for (const [step, command] of path.commands.entries()) {
        const endpoint = forPoint(path, step);
        if (command.kind === 'moveTo') { start = endpoint; continue }
        const first = forPoint(path, step - 1);
        const end = command.kind === 'close' ? start : endpoint;
        if (!first || !end || !(command.kind === 'close' || splittable.has(command.kind))) continue;
        const curve = [first, ...(path.points?.filter(item => item.step === step && item.control) ?? []), end]
          .map(point => new DOMPoint(point.x, point.y).matrixTransform(matrix));
        for (let index = 1; index < 80; index++) {
          const position = index / 80;
          const point = sampleSegment(curve, position);
          const offset = Math.hypot(point.x - event.clientX, point.y - event.clientY);
          if (offset >= best) continue;
          best = offset;
          result = { action: 'insert', path: path.index, step, position };
        }
      }
    }
    return result;
  }

  const insert = (event: MouseEvent, menu: boolean) => {
    if (!(event.target instanceof Element) || event.target.closest('.office-slide-path-point')) return;
    const change = nearest(event);
    if (!change) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    const run = () => submit(change, { path: change.path, step: change.step, restore: true }, true);
    if (menu) app.popups.menu({ x: event.clientX, y: event.clientY, width: 0, height: 0 },
      [{ label: local(['增加顶点', 'Add point']), icon: 'plus', run }]);
    else run();
  };
  node.addEventListener('contextmenu', event => insert(event, true), { signal });
  node.addEventListener('click', event => { if (event.altKey || event.ctrlKey) insert(event, false) }, { capture: true, signal });
  if (!buttons.size) return;
  node.append(controls);
  const preferred = options.selection;
  const entries = [...buttons.values()];
  const compatible = preferred && entries.find(value => value.path.index === preferred.path
    && value.point.step === preferred.step && !value.point.control);
  const first = compatible || entries.find(value => !value.point.control);
  if (first) select(first.path, first.point.step);
  if (preferred?.restore && first) queueMicrotask(() => {
    if (signal.aborted || !controls.isConnected) return;
    paintSelection();
    const tangent = preferred.control && buttons.get(key(preferred.path, preferred.control.step, preferred.control.point))?.button;
    (tangent && !tangent.hidden ? tangent : first.button).focus({ preventScroll: true });
  });
  const observer = new ResizeObserver(paintSelection);
  observer.observe(node);
  signal.addEventListener('abort', () => { observer.disconnect(); controls.remove() }, { once: true });
}
