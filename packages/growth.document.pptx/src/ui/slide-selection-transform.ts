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
import { childDrawingFrame, pageFrame } from '@mokrew/pptx-shared/drawing-frame';
import type { DrawingBounds, DrawingFrame, DrawingTransform } from '@mokrew/pptx-shared/drawing-frame';
import { fitDrawingLine, isStraightDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import { resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry-core';
import { button, element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { resizeAxes, resizeDirections, resizePositions, slideParentGroup, slideSelectionRoots, slideShapeBounds, suppressSlideGestureClick } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import type { SlideResizeDirection } from './slide-canvas-controls.js';
import { slideDrawingTransform, slideGestureReadout } from './slide-canvas-coordinates.js';
import { isSlideLineShape, previewFollowingSlideConnectors } from './slide-connector-controls.js';
import { slideTableResizeCommand, slideTableResizeMinimum } from './slide-table-resize.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Box = DrawingBounds;
type Size = Pick<Box, 'width' | 'height'>;
type Point = { x: number; y: number };
type Draft = { bounds: Box; rotation: number; flipHorizontal: boolean; flipVertical: boolean };
type Pointer = Pick<PointerEvent, 'clientX' | 'clientY' | 'altKey' | 'shiftKey'>;
type Location = {
  shape: Fields; before: Box; parent: Box; axisRatio: number;
  toPage: DOMMatrix; fromPage: DOMMatrix; orientation: DOMMatrix;
};
type Member = Location & { node: HTMLElement; line: boolean };
export type SlideDrawingLocations = ReadonlyMap<string, Location>;
type Options = {
  drawings: SlideDrawingLocations;
  active: () => boolean;
  begin: () => void;
  commit: (commands: SlideCommand) => Promise<void>;
};

const degree = Math.PI / 180;
const emuPerPoint = 12_700;
const different = (a: number, b: number) => Math.abs(a - b) > 1e-7 * Math.max(Math.abs(a), Math.abs(b), 1);
const horizontalLength = (m: DOMMatrixReadOnly) => Math.hypot(m.a, m.b);
const verticalLength = (m: DOMMatrixReadOnly) => Math.hypot(m.c, m.d);
const perpendicular = (m: DOMMatrixReadOnly) =>
  Math.abs(m.a * m.c + m.b * m.d) <= 1e-7 * horizontalLength(m) * verticalLength(m);
const requiresRatio = (shape: Fields) => object(shape.locks).noChangeAspect ?? (shape.type === 'image');
const straightLine = (shape: Fields) => isStraightDrawingLinePreset(object(shape.geometry).preset);
const canRefitLine = (shape: Fields) =>
  straightLine(shape) && !requiresRatio(shape) && !object(shape.locks).noResize && !object(shape.locks).noRot;

export function slideDrawingLocations(shapes: Fields[], size: Size): SlideDrawingLocations {
  const result = new Map<string, Location>();
  function visit(models: Fields[], frame: DrawingFrame, parent: Box, axisRatio: number): void {
    if (!frame.toPage || !frame.fromPage) return;
    const toPage = new DOMMatrix([...frame.toPage]), fromPage = new DOMMatrix([...frame.fromPage]);
    for (const shape of models) {
      const id = stringValue(shape.id);
      const before = slideShapeBounds(shape);
      const rotation = numeric(shape.rotation);
      const orientation = new DOMMatrix().rotate(rotation);
      result.set(id, { shape, before, parent, axisRatio, toPage, fromPage, orientation });
      const children = records(shape.children);
      if (!children.length) continue;
      const child = slideShapeBounds({ bounds: shape.childBounds });
      const bounds = { ...child, width: child.width || before.width, height: child.height || before.height };
      const transform: DrawingTransform = { bounds: before, rotation,
        flipHorizontal: Boolean(shape.flipHorizontal), flipVertical: Boolean(shape.flipVertical) };
      visit(children, childDrawingFrame(frame, id, transform, bounds), bounds,
        axisRatio * (before.width / bounds.width) / (before.height / bounds.height));
    }
  }
  visit(shapes, pageFrame, { ...size, x: 0, y: 0 }, 1);
  return result;
}

function envelope(members: Member[]): Box {
  const corners = members.flatMap(({ before: { x, y, width, height }, orientation, toPage, shape }) => {
    const center = toPage.translate(x + width / 2, y + height / 2).multiply(orientation)
      .scale(shape.flipHorizontal ? -1 : 1, shape.flipVertical ? -1 : 1);
    return [-1, 1].flatMap(i => [-1, 1].map(j => center.transformPoint({ x: i * width / 2, y: j * height / 2 })));
  });
  const x = Math.min(...corners.map(point => point.x)), y = Math.min(...corners.map(point => point.y));
  return { x, y, width: Math.max(...corners.map(point => point.x)) - x, height: Math.max(...corners.map(point => point.y)) - y };
}

function memberBasis(member: Member, page: DOMMatrix): DOMMatrix {
  return member.fromPage.multiply(page).multiply(member.toPage).multiply(member.orientation);
}

function transformMember(member: Member, page: DOMMatrix): Draft {
  const { before, fromPage, toPage, shape } = member;
  const local = fromPage.multiply(page).multiply(toPage);
  const center = local.transformPoint({
    x: before.x + before.width / 2, y: before.y + before.height / 2,
  });
  const basis = local.multiply(member.orientation);
  if (canRefitLine(shape) && !perpendicular(basis)) {
    const inverse = object(shape.geometry).preset === 'lineInv';
    const axes = basis.scale(shape.flipHorizontal ? -1 : 1, shape.flipVertical ? -1 : 1);
    const x = (axes.a * before.width + axes.c * before.height * (inverse ? -1 : 1)) / 2;
    const y = (axes.b * before.width + axes.d * before.height * (inverse ? -1 : 1)) / 2;
    const fitted = fitDrawingLine({ x: center.x - x, y: center.y - y }, { x: center.x + x, y: center.y + y }, inverse, 0);
    if (fitted.bounds.width || fitted.bounds.height) return fitted;
  }
  const width = before.width === 0 ? 0 : Math.max(1, Math.round(before.width * horizontalLength(basis)));
  const height = before.height === 0 ? 0 : Math.max(1, Math.round(before.height * verticalLength(basis)));
  const units = Math.round(Math.atan2(basis.b, basis.a) / degree * 60_000);
  return { bounds: { x: Math.round(center.x - width / 2), y: Math.round(center.y - height / 2), width, height },
    rotation: ((units % 21_600_000 + 21_600_000) % 21_600_000) / 60_000,
    flipHorizontal: Boolean(shape.flipHorizontal), flipVertical: Boolean(shape.flipVertical) };
}

function canScaleGroupOnOneAxis(shape: Fields): boolean {
  return records(shape.children).every(child => !requiresRatio(child)
    && Math.abs(Math.sin(numeric(child.rotation) * degree)) < 1e-7 && canScaleGroupOnOneAxis(child));
}

function selectionPolicy(members: Member[], known: SlideDrawingLocations, roots: string[]) {
  if (!members.length || members.length !== roots.length) {
    const missing: Caption = ['选区包含没有可编辑尺寸的对象', 'A selected drawing has no editable size'];
    return { resize: missing, rotate: missing };
  }
  const included = new Set(roots);
  for (const id of roots) {
    const shape = known.get(id)?.shape;
    const mark = (items: Fields[]) => {
      for (const child of items) {
        included.add(stringValue(child.id));
        mark(records(child.children));
      }
    };
    mark(records(shape?.children));
  }
  const connectionOutside = members.some(({ shape }) => [shape.startConnection, shape.endConnection].some(reference => {
    const id = stringValue(object(reference).shapeId);
    return id && !included.has(id);
  }));
  const locks = members.map(({ shape }) => object(shape.locks));
  const common: Caption | undefined = locks.some(lock => lock.noMove || lock.noSelect)
    ? ['选区中有对象的位置已锁定', 'A selected drawing is locked in position']
    : connectionOutside ? ['先选中连接线所连接的对象', 'Select the drawings attached to the selected connector'] : undefined;
  const resize: Caption | undefined = common ?? (locks.some(lock => lock.noResize)
    ? ['选区中有对象的尺寸已锁定', 'A selected drawing is locked in size'] : undefined);
  const rotate: Caption | undefined = common ?? (locks.some(lock => lock.noRot)
    ? ['选区中有对象的角度已锁定', 'A selected drawing is locked in rotation'] : members.some(({ shape, toPage }) =>
      !canRefitLine(shape) && (!perpendicular(toPage) || different(horizontalLength(toPage), verticalLength(toPage))))
      ? ['父组的非等比变换会使对象斜切', 'Rotating in this parent group would skew the selected drawing'] : undefined);
  const proportion: Caption | undefined = members.some(({ shape }) => requiresRatio(shape))
    ? ['选区中有对象需要保持比例，请使用角柄', 'A selected drawing must keep its proportions. Use a corner handle.']
    : members.some(member => !canRefitLine(member.shape) && (!perpendicular(memberBasis(member, new DOMMatrix().scale(2, 1))) ||
      !perpendicular(memberBasis(member, new DOMMatrix().scale(1, 2))) || !canScaleGroupOnOneAxis(member.shape)))
      ? ['单轴缩放会改变旋转对象或组内对象的形状，请使用角柄等比缩放',
        'One-axis resizing would distort a rotated drawing or group member. Use a corner handle to scale proportionally.'] : undefined;
  return { resize, rotate, proportion };
}

function painter(member: Member) {
  const { node, parent, shape, before, axisRatio, line } = member;
  const { left, top, width, height, transform, transformOrigin } = node.style;
  const vector = node.querySelector<SVGSVGElement>(':scope > .office-slide-geometry');
  const paths = [...vector?.querySelectorAll<SVGPathElement>(':scope > path') ?? []];
  const source = isSlideGeometrySource(shape.geometry) ? shape.geometry : undefined;
  const viewBox = vector?.getAttribute('viewBox') ?? '';
  const outlines = paths.map(path => path.getAttribute('d') ?? '');
  const textBox = node.querySelector<HTMLElement>(':scope > .slide-text-box');
  const textRect = textBox && [textBox.style.left, textBox.style.top, textBox.style.width, textBox.style.height] as const;
  const rotation = numeric(shape.rotation);
  let paintedWidth = before.width, paintedHeight = before.height;
  const refreshText = () => textBox?.dispatchEvent(new Event('slide-text-layout'));
  return {
    paint(draft: Draft) {
      const next = draft.bounds;
      node.style.left = (next.x - parent.x) / parent.width * 100 + '%';
      node.style.top = (next.y - parent.y) / parent.height * 100 + '%';
      node.style.width = Math.max(.2, next.width / parent.width * 100) + '%';
      node.style.height = Math.max(.2, next.height / parent.height * 100) + '%';
      node.style.transform = draft.rotation === rotation && draft.flipHorizontal === Boolean(shape.flipHorizontal)
        && draft.flipVertical === Boolean(shape.flipVertical) ? transform
        : slideDrawingTransform(draft.rotation, axisRatio, draft.flipHorizontal, draft.flipVertical);
      if (vector && source && (next.width !== paintedWidth || next.height !== paintedHeight)) {
        const geometry = resolveDrawingShapeGeometry(source, next.width, next.height);
        if ('paths' in geometry && geometry.paths) {
          const w = line ? Math.max(geometry.view.width, parent.width * .002) : geometry.view.width;
          const h = line ? Math.max(geometry.view.height, parent.height * .002) : geometry.view.height;
          vector.setAttribute('viewBox', `0 0 ${w} ${h}`);
          if (line) node.style.transformOrigin = w === geometry.view.width && h === geometry.view.height ? transformOrigin
            : `${next.width / w * 50}% ${next.height / h * 50}%`;
          paths.forEach((path, index) => path.setAttribute('d', geometry.paths[index]?.d ?? itemAt(outlines, index)));
          const bounds = geometry.textBounds;
          if (textBox && textRect?.[0] && bounds) {
            textBox.style.left = bounds.left / w * 100 + '%';
            textBox.style.top = bounds.top / h * 100 + '%';
            textBox.style.width = (bounds.right - bounds.left) / w * 100 + '%';
            textBox.style.height = (bounds.bottom - bounds.top) / h * 100 + '%';
          }
        }
      }
      if (next.width !== paintedWidth || next.height !== paintedHeight) refreshText();
      paintedWidth = next.width;
      paintedHeight = next.height;
    },
    restore() {
      Object.assign(node.style, { left, top, width, height, transform, transformOrigin });
      vector?.setAttribute('viewBox', viewBox);
      paths.forEach((path, index) => path.setAttribute('d', itemAt(outlines, index)));
      if (textBox && textRect) [textBox.style.left, textBox.style.top, textBox.style.width, textBox.style.height] = textRect;
      refreshText();
    },
  };
}

function resizeGesture(box: Box, direction: SlideResizeDirection, start: Pointer, point: (event: Pointer) => Point,
  minimum: { x: number; y: number }, proportional: boolean) {
  const axes = resizeAxes(direction);
  let last = point(start);
  let draft = box;
  let segment = { from: last, box, centered: start.altKey, keepRatio: proportional || start.shiftKey };
  return (event: Pointer) => {
    const keepRatio = proportional || event.shiftKey;
    if (segment.centered !== event.altKey || segment.keepRatio !== keepRatio) {
      segment = { from: last, box: draft, centered: event.altKey, keepRatio };
    }
    last = point(event);
    const base = segment.box;
    const factor = segment.centered ? 2 : 1;
    const dx = (last.x - segment.from.x) * axes.x * factor;
    const dy = (last.y - segment.from.y) * axes.y * factor;
    let sx = base.width ? 1 + dx / base.width : 1;
    let sy = base.height ? 1 + dy / base.height : 1;
    if (keepRatio) {
      const scale = axes.x && axes.y
        ? (dx * base.width + dy * base.height) / (base.width ** 2 + base.height ** 2) + 1
        : axes.x ? sx : sy;
      sx = sy = Math.max(scale, box.width ? minimum.x / base.width : 0, box.height ? minimum.y / base.height : 0);
    }
    const width = Math.max(minimum.x, base.width * sx);
    const height = Math.max(minimum.y, base.height * sy);
    const edge = (sign: number) => segment.centered || !sign ? .5 : sign < 0 ? 1 : 0;
    draft = { width, height, x: base.x + (base.width - width) * edge(axes.x),
      y: base.y + (base.height - height) * edge(axes.y) };
    const x = box.width ? width / box.width : 1;
    const y = box.height ? height / box.height : 1;
    return { page: new DOMMatrix([x, 0, 0, y, draft.x - x * box.x, draft.y - y * box.y]), frame: draft, angle: 0 };
  };
}

export function mountSlideSelectionFrame(app: Workbench, paper: HTMLElement, slide: Fields, size: Size, signal: AbortSignal,
  options: Options): (nodes: HTMLElement[], primary?: string) => void {
  const models = records(slide.elements);
  const known = options.drawings;
  const frame = element('div', 'office-slide-selection-frame');
  frame.setAttribute('role', 'group');
  frame.setAttribute('aria-label', officeLabel(app, ['多对象选区', 'Multiple drawings']));
  let selected: HTMLElement[] = [];
  let primary: HTMLElement | undefined;
  let members: Member[] = [];
  let cancel: (() => void) | undefined;
  let pending = false;
  let orientedFrame: { box: Box; angle: number } | undefined;

  const position = () => {
    const sheet = paper.getBoundingClientRect();
    if (!sheet.width || !sheet.height || selected.length < 2) return;
    if (orientedFrame) {
      const { box, angle } = orientedFrame;
      frame.style.left = box.x / size.width * 100 + '%';
      frame.style.top = box.y / size.height * 100 + '%';
      frame.style.width = box.width / size.width * 100 + '%';
      frame.style.height = box.height / size.height * 100 + '%';
      frame.style.transform = slideDrawingTransform(angle, (sheet.width / size.width) / (sheet.height / size.height));
    } else {
      const boxes = selected.map(node => node.getBoundingClientRect());
      const left = Math.min(...boxes.map(box => box.left)), right = Math.max(...boxes.map(box => box.right));
      const top = Math.min(...boxes.map(box => box.top)), bottom = Math.max(...boxes.map(box => box.bottom));
      frame.style.left = (left - sheet.left) * 100 / sheet.width + '%';
      frame.style.top = (top - sheet.top) * 100 / sheet.height + '%';
      frame.style.width = (right - left) * 100 / sheet.width + '%';
      frame.style.height = (bottom - top) * 100 / sheet.height + '%';
      frame.style.transform = '';
    }
    if (!frame.isConnected) paper.append(frame);
  };
  const resize = new ResizeObserver(position);
  const transform = new MutationObserver(position);
  const reset = () => {
    cancel?.();
    resize.disconnect();
    transform.disconnect();
    frame.remove();
    delete paper.dataset.slideMultipleSelection;
    primary?.removeAttribute('data-slide-primary');
    primary = undefined;
    selected = [];
    members = [];
  };
  signal.addEventListener('abort', reset, { once: true });

  function gesture(handle: HTMLButtonElement, direction?: SlideResizeDirection): void {
    handle.addEventListener('pointerdown', start => {
      if (handle.disabled || !options.active() || pending || cancel || start.button !== 0 || !members.length) return;
      start.preventDefault();
      start.stopPropagation();
      const sheet = paper.getBoundingClientRect();
      if (!sheet.width || !sheet.height) return;
      options.begin();
      (primary ?? paper).focus({ preventScroll: true });
      const box = envelope(members);
      const point = (event: Pointer): Point => {
        const rect = paper.getBoundingClientRect();
        return { x: (event.clientX - rect.left) * size.width / rect.width, y: (event.clientY - rect.top) * size.height / rect.height };
      };
      const activeMembers = members;
      const moving = new Set(activeMembers.map(member => member.node));
      const paints = activeMembers.map(painter);
      const readout = slideGestureReadout(paper);
      const label = new Intl.NumberFormat(undefined, { maximumFractionDigits: 1 });
      const center = { x: box.x + box.width / 2, y: box.y + box.height / 2 };
      const heading = (event: Pointer) => {
        const p = point(event);
        return Math.atan2(p.y - center.y, p.x - center.x);
      };
      let previousHeading = heading(start);
      let totalAngle = 0;
      const proportional = frame.hasAttribute('data-slide-uniform-selection');
      const minimum = { x: Math.min(1, box.width), y: Math.min(1, box.height) };
      for (const member of activeMembers) {
        const bounds = member.before;
        const min = member.shape.type === 'table' ? slideTableResizeMinimum(member.node, member.shape) : { width: 1, height: 1 };
        const basis = member.toPage.multiply(member.orientation);
        const horizontal = Math.abs(basis.a) >= Math.abs(basis.b);
        const mx = bounds.width ? min.width / bounds.width : 0;
        const my = bounds.height ? min.height / bounds.height : 0;
        minimum.x = Math.max(minimum.x, box.width * (proportional ? Math.max(mx, my) : horizontal ? mx : my));
        minimum.y = Math.max(minimum.y, box.height * (proportional ? Math.max(mx, my) : horizontal ? my : mx));
      }
      const plan = direction ? resizeGesture(box, direction, start, point, minimum, proportional) : (event: Pointer) => {
        const current = heading(event);
        const delta = current - previousHeading;
        previousHeading = current;
        totalAngle += Math.atan2(Math.sin(delta), Math.cos(delta)) / degree;
        const step = event.shiftKey ? 15 : .1;
        const angle = Math.round(totalAngle / step) * step;
        return { page: new DOMMatrix().translate(center.x, center.y).rotate(angle).translate(-center.x, -center.y),
          frame: box, angle };
      };
      const valid = () => {
        const current = paper.getBoundingClientRect();
        return frame.isConnected && members === activeMembers && options.active()
          && Math.abs(current.width - sheet.width) < .1 && Math.abs(current.height - sheet.height) < .1;
      };
      const draw = (next: ReturnType<typeof plan>, values: Draft[]) => {
        orientedFrame = direction ? undefined : { box, angle: next.angle };
        paints.forEach((paint, index) => paint.paint(itemAt(values, index)));
        previewFollowingSlideConnectors(paper, moving, new Map(activeMembers.map(({ node }, index) => [node, itemAt(values, index)])));
        position();
      };
      const restore = () => {
        orientedFrame = undefined;
        paints.forEach(paint => paint.restore());
        previewFollowingSlideConnectors(paper);
        position();
      };
      let moved = false;
      let pointer: Pointer = start;
      const update = (event: Pointer) => {
        const next = plan(event);
        const values = activeMembers.map(member => transformMember(member, next.page));
        return { next, values };
      };
      const paintPreview = ({ next, values }: ReturnType<typeof update>, event: Pointer) => {
        draw(next, values);
        readout.show(direction
          ? label.format(next.frame.width / emuPerPoint) + ' × ' + label.format(next.frame.height / emuPerPoint) + ' pt'
          : label.format(next.angle) + '°', event);
      };
      cancel = trackPointer(start, signal, (event, preview) => {
        if (!valid()) { cancel?.(); return }
        if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
        if (!moved && start.isTrusted) handle.setPointerCapture(start.pointerId);
        moved = true;
        pointer = event;
        const current = update(event);
        preview(() => paintPreview(current, event));
      }, event => {
        cancel = undefined;
        if (handle.hasPointerCapture(start.pointerId)) handle.releasePointerCapture(start.pointerId);
        readout.remove();
        if (!moved) return;
        if (start.isTrusted) suppressSlideGestureClick(start.pointerId);
        if (!event || !valid()) { restore(); return }
        const { next, values } = update(event);
        const edits = activeMembers.flatMap(({ shape, before }, index) => {
          const draft = itemAt(values, index);
          if (draft.rotation === numeric(shape.rotation) && draft.flipHorizontal === Boolean(shape.flipHorizontal)
            && draft.flipVertical === Boolean(shape.flipVertical)
            && (['x','y','width','height'] as const).every(key => before[key] === draft.bounds[key])) return [];
          if (shape.type === 'table' && direction) {
            const edit = slideTableResizeCommand(slide, shape, draft.bounds);
            return edit.kind === 'document.batch' && edit.commands ? edit.commands : [edit];
          }
          return [{ kind: 'presentation.setShapeTransform', slideId: stringValue(slide.id), shapeId: stringValue(shape.id), bounds: draft.bounds,
            ...(draft.rotation === numeric(shape.rotation) ? {} : { rotation: draft.rotation }),
            ...(draft.flipHorizontal === Boolean(shape.flipHorizontal) ? {} : { flipHorizontal: draft.flipHorizontal }),
            ...(draft.flipVertical === Boolean(shape.flipVertical) ? {} : { flipVertical: draft.flipVertical }),
          }];
        });
        if (!edits.length) { restore(); return }
        draw(next, values);
        orientedFrame = undefined;
        position();
        pending = true;
        app.act(async () => {
          try { await options.commit({ kind: 'document.batch', commands: edits }) }
          finally {
            pending = false;
            if (!signal.aborted) restore();
          }
        });
      }, undefined, (event, preview) => {
        if (!moved || !valid() || !['Shift', 'Alt'].includes(event.key)) return;
        pointer = { clientX: pointer.clientX, clientY: pointer.clientY, altKey: event.altKey, shiftKey: event.shiftKey };
        const current = update(pointer);
        preview(() => paintPreview(current, pointer));
      });
    }, { signal });
  }

  const handles = resizeDirections.map(direction => {
    const handle = element('button', 'office-slide-resize-handle');
    handle.type = 'button';
    const [zh, en] = resizePositions[direction];
    handle.setAttribute('aria-label', officeLabel(app, ['选区缩放 · ' + zh, 'Resize selection · ' + en]));
    handle.dataset.direction = direction;
    handle.tabIndex = -1;
    gesture(handle, direction);
    frame.append(handle);
    return { direction, handle };
  });
  const rotate = button(officeLabel(app, ['旋转选区', 'Rotate selection']), () => {}, 'rotate-cw', 'office-slide-rotate-handle');
  rotate.tabIndex = -1;
  frame.append(rotate);
  gesture(rotate);

  return (nodes, id) => {
    reset();
    if (signal.aborted || nodes.length < 2) return;
    const roots = slideSelectionRoots(models, nodes.map(node => node.dataset.slideShape).filter(id => id !== undefined));
    members = nodes.flatMap(node => {
      const id = node.dataset.slideShape;
      if (id === undefined) return [];
      const target = known.get(id);
      if (!target || !roots.includes(id)) return [];
      const line = isSlideLineShape(target.shape);
      const { width, height } = target.before;
      return (line ? width || height : width && height) ? [{ ...target, node, line }] : [];
    });
    selected = nodes;
    primary = nodes.find(node => node.dataset.slideShape === id);
    primary?.setAttribute('data-slide-primary', '');
    const policy = selectionPolicy(members, known, roots);
    frame.toggleAttribute('data-slide-uniform-selection', Boolean(policy.proportion));
    paper.dataset.slideMultipleSelection = '';
    const box = members.length ? envelope(members) : undefined;
    for (const { handle, direction } of handles) {
      const { x, y } = resizeAxes(direction);
      let reason = policy.resize ?? (x && y ? undefined : policy.proportion);
      if (!reason && (x && !box?.width || y && !box?.height)) {
        reason = ['此方向没有可缩放的尺寸', 'The selection has no extent along this axis'];
      }
      handle.disabled = Boolean(reason);
      handle.title = officeLabel(app, reason ?? (policy.proportion
        ? ['拖动等比缩放，Option/Alt 从中心缩放', 'Drag to scale proportionally. Hold Option/Alt to resize from the center.']
        : ['拖动整体缩放，Shift 等比，Option/Alt 从中心缩放',
          'Drag to resize the selection. Hold Shift to keep the ratio or Option/Alt to resize from the center.']));
    }
    rotate.disabled = Boolean(policy.rotate);
    rotate.title = officeLabel(app, policy.rotate ??
      ['绕选区中心旋转，Shift 每 15° 吸附', 'Rotate around the selection center. Hold Shift to snap in 15° steps.']);
    resize.observe(paper);
    const observed = new Set<HTMLElement>();
    for (const node of nodes) for (let target: HTMLElement | undefined = node; target && !observed.has(target); target = slideParentGroup(target)) {
      observed.add(target);
      resize.observe(target);
      transform.observe(target, { attributes: true, attributeFilter: ['style'] });
    }
    position();
  };
}
