import { button, element } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { slideSelectionRoots, slideShapeBounds, slideTargets, trackPointer } from './slide-canvas-controls.js';
import type { Workbench } from './web.js';

type Size = { width: number; height: number };
type Point = { x: number; y: number };
type Axis = 'x' | 'y';
type Command = (mutation: Fields) => void;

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

function projectedShape(shape: Fields) {
  const bounds = slideShapeBounds(shape);
  const angle = numeric(shape.rotation) * Math.PI / 180;
  const width = bounds.width * Math.abs(Math.cos(angle)) + bounds.height * Math.abs(Math.sin(angle));
  const height = bounds.width * Math.abs(Math.sin(angle)) + bounds.height * Math.abs(Math.cos(angle));
  const x = bounds.x + (bounds.width - width) / 2;
  const y = bounds.y + (bounds.height - height) / 2;
  return { x: [x, x + width / 2, x + width], y: [y, y + height / 2, y + height] };
}

export function mountSlideMove(node: HTMLElement, surface: HTMLElement, slide: Fields, shape: Fields, size: Size,
  settings: Fields, signal: AbortSignal, selection: () => readonly string[], select: (ids: string[]) => void,
  blocked: () => boolean, commit: Command): void {
  const box = slideShapeBounds(shape);
  if (object(shape.locks).noMove || !box.width || !box.height) return;
  const id = stringValue(shape.id);
  let suppressClick = false;
  node.addEventListener('click', event => {
    if (!suppressClick) return;
    suppressClick = false;
    event.stopImmediatePropagation();
    event.preventDefault();
  }, { capture: true, signal });
  node.addEventListener('pointerdown', start => {
    suppressClick = false;
    if (blocked() || start.button !== 0 || start.shiftKey || start.metaKey || start.ctrlKey || start.altKey
      || !(start.target instanceof Element) || start.target.closest('button, input, textarea, video, audio, [data-word-math-slot]')) return;
    const selected = selection();
    const hit = start.target.closest<HTMLElement>('[data-slide-shape]');
    const frameMember = shape.groupCompensation && hit?.parentElement === node && !selected.includes(hit.dataset.slideShape ?? '');
    if (hit !== node && !frameMember || node.parentElement !== surface && !selected.includes(id)) return;
    const page = surface.getBoundingClientRect();
    if (!page.width || !page.height) return;
    start.preventDefault();
    start.stopPropagation();
    if (node.tabIndex >= 0) node.focus({ preventScroll: true });

    let gesture: ReturnType<typeof begin> | undefined;
    if (start.isTrusted) node.setPointerCapture(start.pointerId);
    trackPointer(start, signal, event => {
      if (!gesture && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) >= 4) {
        gesture = begin();
        if (gesture && !selected.includes(id)) select([id]);
      }
      gesture?.move(event);
    }, event => {
      if (!gesture) return;
      suppressClick = Boolean(event);
      gesture.finish(event);
    });
    function begin() {
      const items = records(slide.elements);
      const ids = new Set(slideSelectionRoots(items, selected.includes(id) ? selected : [id]));
      const shapes = new Map(slideTargets(items).map(item => [stringValue(item.shape.id), item.shape]));
      const elements = [...surface.querySelectorAll<HTMLElement>('[data-slide-shape]')];
      function anchors(item: HTMLElement, model: Fields) {
        if (item.parentElement === surface) return projectedShape(model);
        const rect = item.getBoundingClientRect();
        const x = (rect.left - page.left) / page.width * size.width;
        const y = (rect.top - page.top) / page.height * size.height;
        const w = rect.width / page.width * size.width;
        const h = rect.height / page.height * size.height;
        return { x: [x, x + w / 2, x + w], y: [y, y + h / 2, y + h] };
      }
      const moving = elements.flatMap(item => {
        const key = item.dataset.slideShape!;
        const model = shapes.get(key);
        if (!model || !ids.has(key) || object(model.locks).noMove || object(model.locks).noSelect) return [];
        const bounds = slideShapeBounds(model);
        if (!bounds.width || !bounds.height) return [];
        return [{ item, key, edges: anchors(item, model), basis: slidePointerCoordinates(item.parentElement!, surface) }];
      });
      if (!moving.length) return;
      const movingNodes = new Set(moving.map(item => item.item));
      const peers = elements.flatMap(item => {
        const model = shapes.get(item.dataset.slideShape!);
        return item.parentElement === surface && model && ![...movingNodes].some(node => node.contains(item) || item.contains(node))
          ? [anchors(item, model)] : [];
      });
      const scale = { x: size.width / page.width, y: size.height / page.height };
      const lines = { x: element('div', 'office-slide-guide office-slide-smart-guide'),
        y: element('div', 'office-slide-guide office-slide-smart-guide') };
      lines.x.dataset.orientation = 'vertical';
      lines.y.dataset.orientation = 'horizontal';
      const fixed = settings.showGuides === true ? records(settings.guides) : [];
      const fixedAt = { x: fixed.filter(line => line.orientation === 'vertical').map(line => numeric(line.position)),
        y: fixed.filter(line => line.orientation === 'horizontal').map(line => numeric(line.position)) };
      const limits = { x: size.width, y: size.height };
      const smartAt = { x: [size.width / 2, ...peers.flatMap(edge => edge.x)],
        y: [size.height / 2, ...peers.flatMap(edge => edge.y)] };
      const edges = (axis: Axis) => {
        if (moving.length === 1) return moving[0]!.edges[axis];
        const a = Math.min(...moving.map(item => item.edges[axis][0]!));
        const b = Math.max(...moving.map(item => item.edges[axis][2]!));
        return [a, (a + b) / 2, b];
      };
      const selectedEdges = { x: edges('x'), y: edges('y') };
      function snap(delta: number, axis: Axis, event: PointerEvent, paint: boolean): number {
        let snapped = delta;
        let match: number | undefined;
        const find = (targets: number[], tolerance: number) => {
          let distance = tolerance;
          for (const at of targets) for (const edge of selectedEdges[axis]) {
            const difference = Math.abs(at - edge - delta);
            if (difference >= distance) continue;
            distance = difference;
            match = at;
            snapped = at - edge;
          }
        };
        if (!event.altKey) {
          find(fixedAt[axis], 7 * scale[axis]);
          if (match === undefined && Math.abs(delta) >= 2 * scale[axis]) {
            find(smartAt[axis], 4 * scale[axis]);
            if (paint && match !== undefined) {
              lines[axis].style[axis === 'x' ? 'left' : 'top'] = match / limits[axis] * 100 + '%';
              if (!lines[axis].isConnected) surface.append(lines[axis]);
            } else if (paint) lines[axis].remove();
          } else if (paint) lines[axis].remove();
        } else if (paint) lines[axis].remove();
        return Math.round(snapped);
      }
      const displacement = (event: PointerEvent, paint: boolean): Point => ({
        x: snap((event.clientX - start.clientX) * scale.x, 'x', event, paint),
        y: snap((event.clientY - start.clientY) * scale.y, 'y', event, paint),
      });
      return {
        move(event: PointerEvent) {
          const { x, y } = displacement(event, true);
          for (const { item, basis } of moving) {
            const offset = new DOMPoint(x / scale.x, y / scale.y, 0, 0).matrixTransform(basis);
            item.style.translate = offset.x + 'px ' + offset.y + 'px';
          }
        },
        finish(event?: PointerEvent) {
          for (const { item } of moving) item.style.translate = '';
          lines.x.remove();
          lines.y.remove();
          if (!event) return;
          const { x, y } = displacement(event, false);
          if (x || y) commit({ kind: 'presentation.nudgeShapes', slideId: slide.id, shapeIds: moving.map(item => item.key), dx: x, dy: y });
        },
      };
    }
  }, { signal });
}

export function mountSlideRotate(app: Workbench, node: HTMLElement, surface: HTMLElement, shape: Fields, signal: AbortSignal,
  paint: (rotation: number) => void, commit: (rotation: number) => void): void {
  const { width, height } = slideShapeBounds(shape);
  if (object(shape.locks).noRot || !width || !height) return;
  const rotation = numeric(shape.rotation);
  const handle = button(officeLabel(app, ['拖动旋转对象', 'Drag to rotate object']), () => {}, 'rotate-cw', 'office-slide-rotate-handle');
  handle.tabIndex = -1;
  handle.addEventListener('pointerdown', start => {
    if (start.button !== 0) return;
    start.preventDefault();
    start.stopPropagation();
    const rect = node.getBoundingClientRect();
    const basis = slidePointerCoordinates(node.parentElement!, surface);
    const heading = (event: PointerEvent) => {
      const point = new DOMPoint(event.clientX - rect.left - rect.width / 2,
        event.clientY - rect.top - rect.height / 2, 0, 0).matrixTransform(basis);
      return Math.atan2(point.y, point.x);
    };
    const from = heading(start);
    const angle = (event: PointerEvent) => {
      const value = rotation + (heading(event) - from) * 180 / Math.PI;
      const step = event.shiftKey ? 15 : .1;
      return (Math.round(value / step) * step % 360 + 360) % 360;
    };
    let moved = false;
    const style = node.style.transform;
    trackPointer(start, signal, event => {
      if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
      moved = true;
      paint(angle(event));
    }, event => {
      node.style.transform = style;
      if (event && moved) commit(angle(event));
    });
  }, { signal });
  node.append(handle);
}

export function mountSlideGuides(app: Workbench, surface: HTMLElement, view: Fields, size: Size, signal?: AbortSignal,
  commit?: Command): void {
  if (view.showGuides !== true) return;
  const guides = records(view.guides);
  for (const [index, guide] of guides.entries()) {
    const horizontal = guide.orientation === 'horizontal';
    const limit = horizontal ? size.height : size.width;
    const current = numeric(guide.position);
    if (current < 0 || current > limit) continue;
    const line = element(commit ? 'button' : 'div', 'office-slide-guide');
    line.dataset.orientation = horizontal ? 'horizontal' : 'vertical';
    const paint = (value: number) => { line.style[horizontal ? 'top' : 'left'] = value / limit * 100 + '%' };
    paint(current);
    surface.append(line);
    if (!(line instanceof HTMLButtonElement) || !signal || !commit) continue;
    line.type = 'button';
    line.classList.add('office-slide-guide-drag');
    line.setAttribute('aria-label', officeLabel(app, horizontal ? ['拖动水平参考线', 'Drag horizontal guide'] : ['拖动垂直参考线', 'Drag vertical guide']));
    const clamp = (value: number) => Math.round(Math.max(0, Math.min(limit, value)));
    const apply = (position: number) => {
      if (position === current) return;
      commit({ kind: 'presentation.setViewProperties', ...view,
        guides: guides.map((item, i) => i === index ? { ...item, position } : item) });
    };
    line.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.stopPropagation();
      start.preventDefault();
      const rect = surface.getBoundingClientRect();
      const delta = (event: PointerEvent) => clamp(current + (horizontal
        ? (event.clientY - start.clientY) / rect.height : (event.clientX - start.clientX) / rect.width) * limit);
      trackPointer(start, signal, event => paint(delta(event)), event => {
        paint(current);
        if (event) apply(delta(event));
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
