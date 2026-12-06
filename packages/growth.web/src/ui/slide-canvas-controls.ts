import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry-core';
import { button, element, field } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';
import { slideReviewObjects } from './slide-review.js';

const emuPerPoint = 12_700;
type Bounds = { x: number; y: number; width: number; height: number };
type Target = { shape: Fields; parent?: Fields; depth: number };
type Handler = (command: Fields) => void;
export type SlideDrawingTool = { kind: 'textBox' | 'connector' | 'ink' | 'inkEraser' } | { kind: 'preset'; preset: string };
export type SlideInspector = 'properties' | 'objects' | 'reading-order' | 'comments' | 'animation';

export function mountSlideDrawingTool(paper: HTMLElement, size: { width: number; height: number }, signal: AbortSignal,
  tool: () => SlideDrawingTool | undefined,
  insert: (tool: SlideDrawingTool, bounds: Bounds, flips: { flipHorizontal: boolean; flipVertical: boolean }) => void): void {
  paper.addEventListener('pointerdown', start => {
    const drawing = tool();
    if (!drawing || drawing.kind === 'ink' || drawing.kind === 'inkEraser' || start.button !== 0) return;
    start.preventDefault();
    start.stopImmediatePropagation();
    const rect = paper.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const x = (value: number) => Math.min(rect.width, Math.max(0, value - rect.left));
    const y = (value: number) => Math.min(rect.height, Math.max(0, value - rect.top));
    const fromX = x(start.clientX), fromY = y(start.clientY);
    const outline = element('div', 'office-slide-marquee');
    const geometry = (event: PointerEvent) => {
      const deltaX = x(event.clientX) - fromX;
      const deltaY = y(event.clientY) - fromY;
      const click = Math.hypot(deltaX, deltaY) < 4;
      const width = click ? Math.min(rect.width, drawing.kind === 'textBox' ? 180 : 110) : Math.max(1, Math.abs(deltaX));
      const height = click ? Math.min(rect.height, drawing.kind === 'textBox' ? 40 : 65) : Math.max(1, Math.abs(deltaY));
      return {
        x: Math.min(rect.width - width, fromX + (click ? 0 : Math.min(0, deltaX))),
        y: Math.min(rect.height - height, fromY + (click ? 0 : Math.min(0, deltaY))),
        width, height, flipHorizontal: !click && deltaX < 0, flipVertical: !click && deltaY < 0,
      };
    };
    trackPointer(start, signal, event => {
      const box = geometry(event);
      if (!outline.isConnected) paper.append(outline);
      outline.style.cssText = `left:${box.x}px;top:${box.y}px;width:${box.width}px;height:${box.height}px`;
    }, event => {
      outline.remove();
      if (!event || drawing !== tool()) return;
      const box = geometry(event);
      insert(drawing, {
        x: Math.round(box.x / rect.width * size.width), y: Math.round(box.y / rect.height * size.height),
        width: Math.max(1, Math.round(box.width / rect.width * size.width)),
        height: Math.max(1, Math.round(box.height / rect.height * size.height)),
      }, { flipHorizontal: box.flipHorizontal, flipVertical: box.flipVertical });
    });
  }, { capture: true, signal });
}

export function slideTargets(items: Fields[], parent?: Fields, depth = 0): Target[] {
  return items.flatMap(shape => [{ shape, parent, depth }, ...slideTargets(records(shape.children), shape, depth + 1)]);
}

export function slideSelectionRoots(shapes: Fields[], ids: readonly string[]): string[] {
  const selected = new Set(ids);
  const parents = new Map(slideTargets(shapes).map(item => [stringValue(item.shape.id), item.parent]));
  return ids.filter(id => {
    for (let parent = parents.get(id); parent; parent = parents.get(stringValue(parent.id))) {
      if (selected.has(stringValue(parent.id))) return false;
    }
    return true;
  });
}

export function slideShapeBounds(shape: Fields): Bounds {
  const rect = object(shape.bounds ?? shape.transform);
  return { x: numeric(rect.x), y: numeric(rect.y), width: numeric(rect.width), height: numeric(rect.height) };
}

export function trackPointer(start: PointerEvent, signal: AbortSignal, move: (event: PointerEvent) => void,
  finish: (event: PointerEvent | undefined) => void): void {
  if (signal.aborted) return;
  const controller = new AbortController();
  const options = { capture: true, signal: controller.signal };
  function stop(event?: PointerEvent): void {
    controller.abort();
    finish(event);
  }
  window.addEventListener('pointermove', event => {
    if (event.pointerId === start.pointerId && event.buttons & 1) move(event);
  }, options);
  window.addEventListener('pointerup', event => {
    if (event.pointerId === start.pointerId) stop(event);
  }, options);
  window.addEventListener('pointercancel', event => {
    if (event.pointerId === start.pointerId) stop();
  }, options);
  window.addEventListener('blur', () => stop(), options);
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape') return;
    event.preventDefault();
    event.stopImmediatePropagation();
    stop();
  }, options);
  signal.addEventListener('abort', () => stop(), { once: true, signal: controller.signal });
}

export function mountSlideCanvasSelection(paper: HTMLElement, slide: Fields, signal: AbortSignal, active: () => boolean,
  selection: () => readonly string[], select: (ids: string[]) => void, command: Handler): void {
  paper.tabIndex = 0;
  paper.addEventListener('pointerdown', start => {
    if (!active() || start.button !== 0 || !(start.target instanceof Element)
      || start.target.closest('[data-slide-shape], button, input, textarea, select')) return;
    start.preventDefault();
    paper.focus({ preventScroll: true });
    const box = paper.getBoundingClientRect();
    const marquee = element('div', 'office-slide-marquee');
    let moved = false;
    const limits = (event: PointerEvent) => ({
      left: Math.min(start.clientX, event.clientX), top: Math.min(start.clientY, event.clientY),
      right: Math.max(start.clientX, event.clientX), bottom: Math.max(start.clientY, event.clientY),
    });
    trackPointer(start, signal, event => {
      if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
      if (!moved) { paper.append(marquee); moved = true }
      const rect = limits(event);
      marquee.style.left = (rect.left - box.left) / box.width * 100 + '%';
      marquee.style.top = (rect.top - box.top) / box.height * 100 + '%';
      marquee.style.width = (rect.right - rect.left) / box.width * 100 + '%';
      marquee.style.height = (rect.bottom - rect.top) / box.height * 100 + '%';
    }, event => {
      marquee.remove();
      if (!event) return;
      if (!moved) { if (!start.shiftKey && !start.metaKey && !start.ctrlKey) select([]); return }
      const rect = limits(event);
      const found = [...paper.querySelectorAll<HTMLElement>(':scope > [data-slide-shape]')].flatMap(node => {
        const bounds = node.getBoundingClientRect();
        return bounds.left >= rect.left && bounds.right <= rect.right && bounds.top >= rect.top && bounds.bottom <= rect.bottom
          ? [node.dataset.slideShape!] : [];
      });
      select(start.shiftKey || start.metaKey || start.ctrlKey ? [...new Set([...selection(), ...found])] : found);
    });
  }, { signal });
  const arrows: Record<string, [number, number]> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
  paper.addEventListener('keydown', event => {
    const arrow = arrows[event.key];
    if (!arrow || !active() || event.metaKey || event.ctrlKey || event.altKey || event.isComposing
      || event.target instanceof Element && event.target.closest('input, textarea, select, button, [contenteditable=true]')) return;
    const ids = new Set(selection());
    if (!ids.size) return;
    event.preventDefault();
    event.stopPropagation();
    const unit = emuPerPoint * (event.shiftKey ? 10 : 1);
    command({ kind: 'presentation.nudgeShapes', slideId: slide.id, shapeIds: [...ids], dx: arrow[0] * unit, dy: arrow[1] * unit });
  }, { signal });
}

type Direction = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
const directions: Direction[] = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'];
const positions: Record<Direction, Caption> = {
  nw: ['左上', 'Top left'], n: ['上', 'Top'], ne: ['右上', 'Top right'], e: ['右', 'Right'],
  se: ['右下', 'Bottom right'], s: ['下', 'Bottom'], sw: ['左下', 'Bottom left'], w: ['左', 'Left'],
};

export function mountSlideResizeHandles(app: Workbench, node: HTMLElement, shape: Fields, signal: AbortSignal, commit: (bounds: Bounds) => void): void {
  const locks = object(shape.locks);
  const before = slideShapeBounds(shape);
  if (locks.noResize || locks.noMove || !(before.width > 0 && before.height > 0)) return;
  const handles = element('div', 'office-slide-resize-handles');
  const corners = new Map<Direction, HTMLButtonElement>();
  for (const direction of directions) {
    const handle = element('button', 'office-slide-resize-handle');
    handle.type = 'button';
    handle.setAttribute('aria-label', officeLabel(app, ['缩放 · ' + positions[direction][0], 'Resize · ' + positions[direction][1]]));
    handle.dataset.direction = direction;
    handle.tabIndex = -1;
    corners.set(direction, handle);
    handles.append(handle);
    handle.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      const center = (key: Direction) => {
        const box = corners.get(key)!.getBoundingClientRect();
        return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
      };
      const origin = center('nw'), east = center('ne'), south = center('sw');
      const horizontal = { x: east.x - origin.x, y: east.y - origin.y };
      const vertical = { x: south.x - origin.x, y: south.y - origin.y };
      const determinant = horizontal.x * vertical.y - horizontal.y * vertical.x;
      if (Math.abs(determinant) < 1) return;
      const angle = numeric(shape.rotation) * Math.PI / 180;
      const flipX = shape.flipHorizontal ? -1 : 1;
      const flipY = shape.flipVertical ? -1 : 1;
      const xSign = direction.includes('e') ? 1 : direction.includes('w') ? -1 : 0;
      const ySign = direction.includes('s') ? 1 : direction.includes('n') ? -1 : 0;
      const initialStyle = [node.style.left, node.style.top, node.style.width, node.style.height];
      const toPercent = (value: number, axis: number) => value / (axis % 2 ? before.height : before.width) * parseFloat(initialStyle[axis % 2 + 2]!);
      let moved = false;
      const resize = (event: PointerEvent) => {
        const x = event.clientX - start.clientX, y = event.clientY - start.clientY;
        const localX = (x * vertical.y - y * vertical.x) / determinant;
        const localY = (horizontal.x * y - horizontal.y * x) / determinant;
        let scaleX = Math.max(1 / before.width, 1 + localX * xSign);
        let scaleY = Math.max(1 / before.height, 1 + localY * ySign);
        if (locks.noChangeAspect || event.shiftKey) {
          const dominant = Math.abs(scaleX - 1) >= Math.abs(scaleY - 1) ? scaleX : scaleY;
          scaleX = scaleY = Math.max(dominant, 1 / before.width, 1 / before.height);
        }
        const width = Math.max(1, Math.round(before.width * scaleX));
        const height = Math.max(1, Math.round(before.height * scaleY));
        const shiftX = (width - before.width) * xSign * flipX / 2;
        const shiftY = (height - before.height) * ySign * flipY / 2;
        return {
          x: Math.round(before.x + Math.cos(angle) * shiftX - Math.sin(angle) * shiftY + (before.width - width) / 2),
          y: Math.round(before.y + Math.sin(angle) * shiftX + Math.cos(angle) * shiftY + (before.height - height) / 2),
          width, height,
        };
      };
      trackPointer(start, signal, event => {
        if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
        moved = true;
        const next = resize(event);
        node.style.left = parseFloat(initialStyle[0]!) + toPercent(next.x - before.x, 0) + '%';
        node.style.top = parseFloat(initialStyle[1]!) + toPercent(next.y - before.y, 1) + '%';
        node.style.width = toPercent(next.width, 0) + '%';
        node.style.height = toPercent(next.height, 1) + '%';
      }, event => {
        [node.style.left, node.style.top, node.style.width, node.style.height] = initialStyle as [string, string, string, string];
        if (event && moved) commit(resize(event));
      });
    }, { signal });
  }
  node.append(handles);
}

export async function mountSlideAdjustmentHandles(app: Workbench, node: HTMLElement, vector: SVGSVGElement, shape: Fields,
  signal: AbortSignal, commit: (handle: number, values: Record<string,number>) => void): Promise<void> {
  if (object(shape.locks).noAdjustHandles === true) return;
  const { width, height } = slideShapeBounds(shape);
  if (!(width > 0 && height > 0)) return;
  const model = object(shape.geometry);
  const geometry = model as DrawingGeometrySource;
  const points = records(model.handles);
  if (!points.length || !Array.isArray(geometry.adjustments)) return;
  const { drawingShapeHandleAxes, resolveDrawingShapeGeometry, solveDrawingShapeHandle } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (signal.aborted) return;
  const handles = element('div','office-slide-adjustment-handles');
  const outlines = [...vector.querySelectorAll<SVGPathElement>(':scope > path')];
  const sourcePaths = outlines.map(path => path.getAttribute('d') ?? '');
  for (const [index, point] of points.entries()) {
    const axes = drawingShapeHandleAxes(geometry,width,height,index);
    if (!axes.length) continue;
    const handle = element('button','office-slide-adjustment-handle');
    handle.type = 'button';
    handle.dataset.adjustmentHandle = String(index);
    const label = officeLabel(app,['调整形状','Adjust shape']) + ' ' + (index + 1);
    handle.setAttribute('aria-label',label);
    handle.title = label;
    function place(target: Fields): void {
      handle.style.left = numeric(target.x) / width * 100 + '%';
      handle.style.top = numeric(target.y) / height * 100 + '%';
    }
    place(point);
    function update(local: { x: number; y: number }) {
      return solveDrawingShapeHandle(geometry,width,height,index,local);
    }
    function paint(values: Record<string,number>) {
      const updated = resolveDrawingShapeGeometry({ ...geometry, adjustments: [...geometry.adjustments,
        ...Object.entries(values).map(([name,value]) => ({ name, formula: 'val ' + value }))] },width,height);
      if (!('paths' in updated)) return;
      outlines.forEach((outline, at) => outline.setAttribute('d',updated.paths[at]?.d ?? ''));
      const current = updated.handles[index];
      if (current) place(current);
    }
    function apply(values: Record<string,number>) {
      if (Object.keys(values).length) commit(index,values);
    }
    handle.addEventListener('pointerdown', start => {
      if (start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      handle.focus({ preventScroll: true });
      const inverse = vector.getScreenCTM()?.inverse();
      if (!inverse) return;
      const local = (event: PointerEvent) => new DOMPoint(event.clientX,event.clientY).matrixTransform(inverse);
      let frame = 0;
      let moved = false;
      trackPointer(start, signal, move => {
        if (!moved && Math.hypot(move.clientX-start.clientX,move.clientY-start.clientY) < 2) return;
        moved = true;
        cancelAnimationFrame(frame);
        frame = requestAnimationFrame(() => { if (!signal.aborted) paint(update(local(move))) });
      }, finish => {
        cancelAnimationFrame(frame);
        outlines.forEach((outline, at) => outline.setAttribute('d',sourcePaths[at]!));
        place(point);
        if (finish && moved) apply(update(local(finish)));
      });
    }, { signal });
    handle.addEventListener('keydown', event => {
      const offset = { ArrowLeft: [-1,0], ArrowRight: [1,0], ArrowUp: [0,-1], ArrowDown: [0,1] }[event.key];
      if (!offset) return;
      event.preventDefault();
      event.stopPropagation();
      const scale = event.shiftKey ? 10 : 1;
      apply(update({
        x: numeric(point.x) + offset[0]! * width / 100 * scale,
        y: numeric(point.y) + offset[1]! * height / 100 * scale,
      }));
    }, { signal });
    handles.append(handle);
  }
  if (handles.childElementCount) node.append(handles);
}

export function mountSlideObjectList(app: Workbench, target: HTMLElement, slide: Fields, selected: readonly string[],
  select: (id: string, toggle: boolean) => void, command: (command: Fields) => Promise<void>): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  const list = element('div', 'office-slide-object-list');
  list.setAttribute('aria-label', local(['幻灯片对象', 'Slide objects']));
  for (const { shape, depth } of slideTargets(records(slide.elements))) {
    const id = String(shape.id);
    const name = stringValue(shape.name) || id;
    const native = (kind: string, args: Fields) => command({ kind: 'presentation.' + kind, slideId: slide.id, shapeId: id, ...args });
    const row = element('div', 'office-slide-object-row');
    row.style.paddingInlineStart = Math.min(depth, 8) * 10 + 'px';
    row.dataset.slideObject = id;
    row.dataset.hiddenObject = String(shape.hidden === true);
    const item = button(name, event => select(id, event.shiftKey || event.metaKey || event.ctrlKey), undefined, 'office-nav-item');
    item.setAttribute('aria-pressed', String(selected.includes(id)));
    const rename = button(local(['重命名对象', 'Rename object']), event =>
      app.form(event.currentTarget as HTMLElement, [{ id: 'name', label: local(['对象名称', 'Object name']), value: name }],
        ({ name }) => native('setShapeName', { name: name?.trim() })), 'pencil');
    item.addEventListener('keydown', event => {
      if (event.key === 'F2') { event.preventDefault(); rename.click() }
    });
    const visibility = button(shape.hidden ? local(['显示对象', 'Show object']) : local(['隐藏对象', 'Hide object']),
      () => app.act(() => native('setShapeHidden', { hidden: shape.hidden !== true })), shape.hidden ? 'eye-off' : 'eye');
    const locked = object(shape.locks).noMove === true;
    const lock = button(local(['锁定对象位置', 'Lock object position']),
      () => app.act(() => native('setShapeLocks', { locks: { noMove: !locked } })), locked ? 'lock' : 'lock-open');
    lock.setAttribute('aria-pressed', String(locked));
    row.append(item, rename, lock, visibility);
    list.append(row);
  }
  target.append(list);
}

export function mountSlideReadingOrder(app: Workbench, target: HTMLElement, slide: Fields, selected: readonly string[],
  select: (id: string) => void, command: (command: Fields) => Promise<void>): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  const objects = slideReviewObjects(slide);
  const participating = objects.filter(shape => shape.decorative !== true);
  const list = element('div', 'office-slide-object-list');
  list.setAttribute('role', 'list');
  list.setAttribute('aria-label', local(['阅读顺序', 'Reading order']));
  target.append(element('p', 'office-slide-order-note muted', local([
    '辅助技术按编号朗读。移动对象可能改变重叠区域的前后层次。',
    'Assistive technology reads objects in numbered order. Moving objects can change how they overlap.',
  ])), list);
  let position = 0;
  for (const shape of objects) {
    const id = stringValue(shape.id);
    const name = stringValue(shape.name) || id;
    const decorative = shape.decorative === true;
    const index = decorative ? -1 : position++;
    const row = element('div', 'office-slide-object-row office-slide-order-row');
    row.setAttribute('role', 'listitem');
    row.dataset.slideObject = id;
    row.dataset.slideReadingOrder = decorative ? '' : String(index + 1);
    const ordinal = element('span', 'muted', row.dataset.slideReadingOrder || '–');
    if (decorative) ordinal.setAttribute('aria-hidden', 'true');
    const item = button(name, () => select(id), undefined, 'office-nav-item');
    item.setAttribute('aria-pressed', String(selected.includes(id)));
    const summary = stringValue(shape.description) || stringValue(shape.title);
    if (summary) item.setAttribute('aria-description', summary);
    item.title = summary ? name + '\n' + summary : name;
    const native = (kind: string, attributes: Fields) => app.act(() => command({
      kind: 'presentation.' + kind, slideId: slide.id, shapeId: id, ...attributes,
    }));
    const changeMark = button(local(['标记为装饰性', 'Mark as decorative']),
      () => native('setShapeDecorative', { decorative: !decorative }), 'sparkles');
    changeMark.setAttribute('aria-pressed', String(decorative));
    const orderButton = (direction: -1 | 1, caption: Caption, glyph: string) => {
      const anchor = decorative ? undefined : participating[index + direction];
      const control = button(local(caption), () => native('reorderShape', {
        relativeToShapeId: anchor?.id, placement: direction < 0 ? 'before' : 'after',
      }), glyph);
      control.disabled = !anchor;
      return control;
    };
    row.append(ordinal, item, changeMark,
      orderButton(-1, ['提到前面朗读', 'Read earlier'], 'chevron-up'),
      orderButton(1, ['放到后面朗读', 'Read later'], 'chevron-down'));
    list.append(row);
  }
}

export function mountSlideGeometry(app: Workbench, target: HTMLElement, slide: Fields, shape: Fields, command: Handler): void {
  const bounds = slideShapeBounds(shape);
  if (!(bounds.width > 0 && bounds.height > 0)) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const locks = object(shape.locks);
  const group = element('div', 'office-slide-geometry-fields');
  function section(caption: Caption) {
    const panel = element('div', 'office-slide-geometry-group');
    panel.setAttribute('role', 'group');
    panel.setAttribute('aria-label', local(caption));
    const heading = element('div', 'office-slide-geometry-heading');
    heading.append(element('span', '', local(caption)));
    const fields = element('div', 'office-slide-geometry-inputs');
    panel.append(heading, fields);
    group.append(panel);
    return { heading, fields };
  }
  const position = section(['位置（pt）', 'Position (pt)']);
  const size = section(['尺寸（pt）', 'Size (pt)']);
  const labels: [keyof Bounds, Caption, Caption][] = [
    ['x', ['左', 'Left'], ['左（pt）', 'Left (pt)']],
    ['y', ['上', 'Top'], ['上（pt）', 'Top (pt)']],
    ['width', ['宽', 'Width'], ['宽（pt）', 'Width (pt)']],
    ['height', ['高', 'Height'], ['高（pt）', 'Height (pt)']],
  ];
  for (const [key, label, accessibleLabel] of labels) {
    const control = element('input');
    control.type = 'number';
    control.step = 'any';
    const current = String(Number((bounds[key] / emuPerPoint).toFixed(5)));
    control.value = current;
    control.setAttribute('aria-label', local(accessibleLabel));
    const side = key === 'width' || key === 'height';
    control.disabled = Boolean(side ? locks.noResize : locks.noMove);
    if (side) control.min = String(1 / emuPerPoint);
    control.addEventListener('change', () => {
      const value = Math.round(control.valueAsNumber * emuPerPoint);
      if (!Number.isSafeInteger(value) || side && value < 1) { control.value = current; return }
      const next = { ...bounds, [key]: value };
      if (side && locks.noChangeAspect) {
        const other = key === 'width' ? 'height' : 'width';
        next[other] = Math.max(1, Math.round(bounds[other] * value / bounds[key]));
      }
      control.blur();
      command({ kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: shape.id, bounds: next });
    });
    control.addEventListener('keydown', event => {
      if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); control.blur() }
    });
    (side ? size.fields : position.fields).append(field(local(label), control));
  }
  const locked = locks.noChangeAspect === true;
  const ratio = button(local(['锁定宽高比', 'Lock aspect ratio']), () => command({
    kind: 'presentation.setShapeLocks', slideId: slide.id, shapeId: shape.id, locks: { noChangeAspect: !locked },
  }), locked ? 'lock' : 'lock-open');
  ratio.setAttribute('aria-pressed', String(locked));
  size.heading.append(ratio);
  target.append(group);
}
