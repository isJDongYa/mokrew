import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry-core';
import { isStraightDrawingLinePreset, snapDrawingLineEndpoint } from '@mokrew/document/drawing/drawing-line';
import { button, element, field } from '@mokrew/workbench/ui/elements';
import { numeric, object, officeLabel, records, stringValue } from '@mokrew/workbench/ui/values';
import type { Caption, Fields } from '@mokrew/workbench/ui/values';
import type { Workbench } from './web.js';

import { slideGestureReadout, slidePointerCoordinates, slidePreviewFrame } from './slide-canvas-coordinates.js';
import { slideTextAutofits } from './slide-text-layout.js';

function slideReviewObjects(slide: Fields): Fields[] {
  return records(slide.elements).filter(shape => stringValue(shape.id) && shape.type !== 'content-part' && shape.hidden !== true);
}

const emuPerPoint = 12_700;
export const slideSurfaceDeactivated = 'slide-surface-deactivated';
const slideTouchModeChanged = 'slide-touch-mode-changed';
type Bounds = { x: number; y: number; width: number; height: number };
type Target = { shape: Fields; parent?: Fields; depth: number };
type Handler = (command: Fields) => void;
export type SlideDrawingTool = { kind:'textBox'; vertical?:boolean } | { kind: 'ink' | 'inkHighlighter' | 'inkEraser' }
  | { kind: 'freeform' | 'curve' }
  | { kind: 'connector'; preset?: string }
  | { kind: 'preset'; preset: string }
  | { kind: 'table'; rows: number; columns: number; headerScheme?: string };
export type SlideInspector = 'background' | 'properties' | 'objects' | 'reading-order' | 'comments' | 'animation' | 'diagram';

export function mountSlideDrawingTool(paper: HTMLElement, size: { width: number; height: number }, signal: AbortSignal,
  tool: () => SlideDrawingTool | undefined,
  insert: (tool: SlideDrawingTool, bounds: Bounds, flips: { flipHorizontal: boolean; flipVertical: boolean }) => void,
  cancel: () => void): void {
  paper.addEventListener('pointerdown', start => {
    const drawing = tool();
    if (!drawing || ['ink', 'inkHighlighter', 'inkEraser', 'freeform', 'curve'].includes(drawing.kind) || start.button !== 0) return;
    start.preventDefault();
    start.stopImmediatePropagation();
    const rect = paper.getBoundingClientRect();
    if (!rect.width || !rect.height) return;
    const x = (value: number) => Math.min(rect.width, Math.max(0, value - rect.left));
    const y = (value: number) => Math.min(rect.height, Math.max(0, value - rect.top));
    const fromX = x(start.clientX), fromY = y(start.clientY);
    const scaleX = size.width / rect.width, scaleY = size.height / rect.height;
    const line = drawing.kind === 'connector';
    const straight = line && (drawing.preset ?? 'straightConnector1') === 'straightConnector1';
    const supportsModifiers = line || drawing.kind === 'preset';
    const outline = element('div', 'office-slide-marquee');
    if (straight) outline.classList.add('office-slide-line-placement');
    if (drawing.kind === 'table') {
      outline.classList.add('office-slide-table-placement');
      outline.style.backgroundSize = `${100 / drawing.columns}% ${100 / drawing.rows}%`;
    }
    const geometry = (event: PointerEvent, modifiers: { shiftKey: boolean; altKey: boolean } = event) => {
      let deltaX = x(event.clientX) - fromX;
      let deltaY = y(event.clientY) - fromY;
      const click = Math.hypot(deltaX, deltaY) < 4;
      const centered = !click && supportsModifiers && modifiers.altKey;
      const constrained = !click && supportsModifiers && modifiers.shiftKey;
      if (constrained) {
        const nativeX = deltaX * scaleX, nativeY = deltaY * scaleY;
        if (line) {
          const snapped = snapDrawingLineEndpoint({ x: 0, y: 0 }, { x: nativeX, y: nativeY });
          deltaX = snapped.x / scaleX;
          deltaY = snapped.y / scaleY;
          if (Math.abs(deltaX) < .0001) deltaX = 0;
          if (Math.abs(deltaY) < .0001) deltaY = 0;
        } else {
          const side = Math.max(Math.abs(nativeX), Math.abs(nativeY));
          deltaX = side / scaleX * (Math.sign(nativeX) || (fromX <= rect.width / 2 ? 1 : -1));
          deltaY = side / scaleY * (Math.sign(nativeY) || (fromY <= rect.height / 2 ? 1 : -1));
        }
      }
      if (centered || constrained) {
        const availableX = centered ? Math.min(fromX, rect.width - fromX) : deltaX < 0 ? fromX : rect.width - fromX;
        const availableY = centered ? Math.min(fromY, rect.height - fromY) : deltaY < 0 ? fromY : rect.height - fromY;
        const fit = Math.min(1, deltaX ? availableX / Math.abs(deltaX) : Infinity, deltaY ? availableY / Math.abs(deltaY) : Infinity);
        deltaX *= fit;
        deltaY *= fit;
      }
      const defaultWidth = drawing.kind === 'table' ? rect.width * .45 : drawing.kind === 'textBox' ? 180 : 110;
      const defaultHeight = drawing.kind === 'table' ? rect.height * .35 : drawing.kind === 'textBox' ? 40 : 65;
      const factor = centered ? 2 : 1;
      const width = click ? Math.min(rect.width, defaultWidth) : Math.max(constrained ? 1 / scaleX : 1, factor * Math.abs(deltaX));
      const height = click ? Math.min(rect.height, defaultHeight) : Math.max(constrained ? 1 / scaleY : 1, factor * Math.abs(deltaY));
      const left = fromX + (centered ? -width / 2 : click ? 0 : Math.min(0, deltaX));
      const top = fromY + (centered ? -height / 2 : click ? 0 : Math.min(0, deltaY));
      return {
        x: Math.max(0, Math.min(rect.width - width, left)),
        y: Math.max(0, Math.min(rect.height - height, top)),
        width, height, flipHorizontal: !click && deltaX < 0, flipVertical: !click && deltaY < 0,
      };
    };
    const paint = (box: ReturnType<typeof geometry>) => {
      if (!outline.isConnected) paper.append(outline);
      if (straight) {
        const dx = box.flipHorizontal ? -box.width : box.width, dy = box.flipVertical ? -box.height : box.height;
        outline.style.left = (box.x + (box.flipHorizontal ? box.width : 0)) + 'px';
        outline.style.top = (box.y + (box.flipVertical ? box.height : 0)) + 'px';
        outline.style.width = Math.hypot(dx, dy) + 'px';
        outline.style.transform = `rotate(${Math.atan2(dy, dx)}rad)`;
        return;
      }
      outline.style.left = box.x + 'px';
      outline.style.top = box.y + 'px';
      outline.style.width = box.width + 'px';
      outline.style.height = box.height + 'px';
    };
    let pointer: PointerEvent | undefined;
    trackPointer(start, signal, (event, preview) => {
      pointer = event;
      preview(() => paint(geometry(event)));
    }, event => {
      outline.remove();
      if (start.isTrusted) suppressSlideGestureClick(start.pointerId);
      if (!event || drawing !== tool()) return;
      const box = geometry(event);
      insert(drawing, {
        x: Math.round(box.x * scaleX), y: Math.round(box.y * scaleY),
        width: Math.max(1, Math.round(box.width * scaleX)), height: Math.max(1, Math.round(box.height * scaleY)),
      }, { flipHorizontal: box.flipHorizontal, flipVertical: box.flipVertical });
    }, () => {
      if (drawing === tool()) cancel();
    }, (event, preview) => {
      if (!supportsModifiers || !pointer || !['Shift', 'Alt'].includes(event.key)) return;
      const box = geometry(pointer, event);
      preview(() => paint(box));
    });
  }, { capture: true, signal });
}

export function slideTargets(items: Fields[], parent?: Fields, depth = 0, frontFirst = false): Target[] {
  const siblings = frontFirst ? items.toReversed() : items;
  return siblings.flatMap(shape => [
    { shape, parent, depth }, ...slideTargets(records(shape.children), shape, depth + 1, frontFirst),
  ]);
}

const selectedSlideShape = '[data-slide-shape].office-active-object';

export function slideParentGroup(node: HTMLElement): HTMLElement | undefined {
  return node.parentElement?.closest<HTMLElement>('.office-slide-group[data-slide-shape]') ?? undefined;
}

export function slideGroupTarget(node: HTMLElement, individual = false): HTMLElement {
  if (individual || node.matches(selectedSlideShape)) return node;
  let target = node;
  for (let parent = slideParentGroup(node); parent; parent = slideParentGroup(parent)) {
    if (parent.matches(selectedSlideShape) || parent.querySelector(selectedSlideShape)) break;
    target = parent;
  }
  return target;
}

export function mountSlideCanvasHover(paper: HTMLElement, signal: AbortSignal, active: () => boolean): () => void {
  let hovered: HTMLElement | undefined;
  let pressed: number | undefined;
  const preview = slidePreviewFrame(signal);
  const paint = (next?: HTMLElement) => {
    if (next === hovered) return;
    hovered?.removeAttribute('data-slide-hover');
    hovered = next;
    hovered?.setAttribute('data-slide-hover', '');
  };
  const reset = () => { preview.cancel(); pressed = undefined; paint(); };
  const update = (target: EventTarget | null, individual: boolean) => {
    const shape = target instanceof Element && active() && !paper.hasAttribute('data-slide-editor-preview')
      && !paper.querySelector('[data-slide-cropping]') ? target.closest<HTMLElement>('[data-slide-shape]') : undefined;
    paint(shape && paper.contains(shape) ? slideGroupTarget(shape, individual) : undefined);
  };
  const move = (event: PointerEvent) => {
    if (pressed === undefined && !event.buttons && event.pointerType === 'mouse') {
      preview.schedule(() => update(event.target, event.altKey));
    }
  };
  paper.addEventListener('pointerover', move, { signal });
  paper.addEventListener('pointermove', move, { signal });
  paper.addEventListener('pointerleave', () => { if (pressed === undefined) reset() }, { signal });
  paper.addEventListener('pointerdown', event => {
    if (event.pointerType !== 'mouse' || event.button !== 0 || pressed !== undefined) return;
    preview.cancel();
    update(event.target, event.altKey);
    pressed = event.pointerId;
  }, { capture: true, signal });
  const end = (event: PointerEvent) => {
    if (pressed !== event.pointerId) return;
    pressed = undefined;
    if (event.type === 'pointerup') update(paper.ownerDocument.elementFromPoint(event.clientX, event.clientY), event.altKey);
    else paint();
  };
  const window = paper.ownerDocument.defaultView;
  for (const event of ['pointerup', 'pointercancel', 'lostpointercapture'] as const) {
    window?.addEventListener(event, end, { capture: true, signal });
  }
  window?.addEventListener('blur', reset, { signal });
  signal.addEventListener('abort', reset, { once: true });
  return reset;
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

export type SlidePreview = (paint: () => void) => void;

export function suppressSlideGestureClick(pointerId: number, scope?: AbortSignal): void {
  const controller = new AbortController();
  const options = { capture: true, signal: controller.signal };
  window.addEventListener('pointerdown', event => {
    if (event.pointerId === pointerId) controller.abort();
  }, options);
  window.addEventListener('click', event => {
    if (!event.detail || event instanceof PointerEvent && event.pointerId !== pointerId) return;
    controller.abort();
    event.preventDefault();
    event.stopImmediatePropagation();
  }, options);
  window.addEventListener('blur', () => controller.abort(), { signal: controller.signal });
  scope?.addEventListener('abort', () => controller.abort(), { once: true, signal: controller.signal });
}

export function trackPointer(start: PointerEvent, signal: AbortSignal, move: (event: PointerEvent, preview: SlidePreview) => void,
  finish: (event: PointerEvent | undefined) => void, escape?: () => void,
  modifierChange?: (event: KeyboardEvent, preview: SlidePreview) => void): (() => void) | undefined {
  if (signal.aborted) return;
  const controller = new AbortController();
  const options = { capture: true, signal: controller.signal };
  const preview = slidePreviewFrame(controller.signal);
  const target = start.currentTarget instanceof Element ? start.currentTarget : undefined;
  const owner = start.view ?? target?.ownerDocument.defaultView ?? window;
  function stop(event?: PointerEvent): void {
    if (controller.signal.aborted) return;
    controller.abort();
    finish(event);
  }
  owner.addEventListener('pointermove', event => {
    if (event.pointerId === start.pointerId && event.buttons & 1) move(event, preview.schedule);
  }, options);
  owner.addEventListener('pointerup', event => {
    if (event.pointerId === start.pointerId) stop(event);
  }, options);
  owner.addEventListener('pointercancel', event => {
    if (event.pointerId === start.pointerId) stop();
  }, options);
  owner.addEventListener('lostpointercapture', event => {
    if (event.pointerId === start.pointerId) stop();
  }, options);
  owner.addEventListener('blur', () => stop(), { signal: controller.signal });
  owner.addEventListener('keydown', event => {
    if (event.key !== 'Escape') { modifierChange?.(event, preview.schedule); return }
    event.preventDefault();
    event.stopImmediatePropagation();
    stop();
    escape?.();
  }, options);
  if (modifierChange) owner.addEventListener('keyup', event => modifierChange(event, preview.schedule), options);
  const surface = target?.closest('.slide-surface') ?? target?.querySelector(':scope > .slide-surface');
  surface?.addEventListener(slideSurfaceDeactivated, () => stop(), { once: true, signal: controller.signal });
  signal.addEventListener('abort', () => stop(), { once: true, signal: controller.signal });
  return stop;
}

export function mountSlideCanvasTouch(paper: HTMLElement, signal: AbortSignal, available: () => boolean): void {
  let touch: { id: number; x: number; y: number; target: Element; timer: number } | undefined;
  let lastPress: { x: number; y: number; time: number } | undefined;
  const clear = () => { if (touch) clearTimeout(touch.timer); touch = undefined };
  paper.addEventListener('pointerdown', event => {
    if (event.pointerType !== 'touch' && event.pointerType !== 'mouse' && event.pointerType !== 'pen') return;
    if ((event.pointerType === 'touch') !== paper.hasAttribute('data-slide-touch')) {
      paper.toggleAttribute('data-slide-touch', event.pointerType === 'touch');
      paper.dispatchEvent(new Event(slideTouchModeChanged));
    }
    if (!event.isPrimary || event.pointerType !== 'touch' || !available()) return;
    const target = event.target;
    if (!(target instanceof Element) || !target.closest('[data-slide-shape]')
      || target.closest('button, input, textarea, select, a, [data-slide-inline-editor], [contenteditable="true"]')) return;
    const press = { id: event.pointerId, x: event.clientX, y: event.clientY, target, timer: 0 };
    press.timer = window.setTimeout(() => {
      if (touch !== press || !target.isConnected || !available()) return;
      touch = undefined;
      const menu = new MouseEvent('contextmenu', { button: 2, bubbles: true, cancelable: true, clientX: press.x, clientY: press.y });
      if (!target.dispatchEvent(menu)) {
        lastPress = { x: press.x, y: press.y, time: performance.now() };
        suppressSlideGestureClick(press.id, signal);
      }
    }, 520);
    touch = press;
  }, { signal, capture: true });
  const captured = { signal, capture: true };
  window.addEventListener('pointerdown', clear, captured);
  window.addEventListener('pointermove', event => {
    if (touch && (event.pointerId !== touch.id || Math.hypot(event.clientX - touch.x, event.clientY - touch.y) > 8)) clear();
  }, captured);
  window.addEventListener('pointerup', clear, captured);
  window.addEventListener('pointercancel', clear, captured);
  paper.addEventListener('contextmenu', event => {
    if (!event.isTrusted || !('pointerType' in event) || event.pointerType !== 'touch') return;
    clear();
    if (lastPress && performance.now() - lastPress.time < 700 && Math.hypot(event.clientX - lastPress.x, event.clientY - lastPress.y) < 8) {
      event.preventDefault();
      event.stopImmediatePropagation();
    }
  }, captured);
  paper.addEventListener(slideSurfaceDeactivated, clear, { signal });
  signal.addEventListener('abort', clear, { once: true });
}

export function mountSlideCanvasSelection(paper: HTMLElement, slide: Fields, signal: AbortSignal, active: () => boolean,
  selection: () => readonly string[], select: (ids: string[], backgroundClick?: boolean) => void, leave: () => void,
  nudge: (event: KeyboardEvent, ids: string[], dx: number, dy: number) => void,
  erase: (ids: string[]) => void, duplicate: (ids: string[]) => void): void {
  paper.tabIndex = 0;
  const workspace = paper.parentElement?.closest<HTMLElement>('.office-slide-workspace') ?? paper;
  workspace.addEventListener('pointerdown', start => {
    if (!active() || start.button !== 0 || !(start.target instanceof Element)
      || start.target.closest('[data-slide-shape], button, input, textarea, select')) return;
    const box = paper.getBoundingClientRect();
    if (!box.width || !box.height) return;
    start.preventDefault();
    paper.focus({ preventScroll: true });
    const origin = { x: (start.clientX - box.left) / box.width, y: (start.clientY - box.top) / box.height };
    const marquee = element('div', 'office-slide-marquee');
    const prior = [...selection()];
    const selected = [...paper.querySelectorAll<HTMLElement>(selectedSlideShape)];
    const parent = selected[0] && selected.length === prior.length ? slideParentGroup(selected[0]) : undefined;
    const scope = parent && selected.every(node => slideParentGroup(node) === parent) ? parent : paper;
    const candidates = [...scope.querySelectorAll<HTMLElement>(':scope > [data-slide-shape]')];
    const additive = start.shiftKey || start.metaKey || start.ctrlKey;
    let moved = false;
    const limits = (event: PointerEvent, frame: DOMRect) => {
      const x = frame.left + origin.x * frame.width;
      const y = frame.top + origin.y * frame.height;
      return { left: Math.min(x, event.clientX), top: Math.min(y, event.clientY),
        right: Math.max(x, event.clientX), bottom: Math.max(y, event.clientY) };
    };
    const within = (node: HTMLElement, region: ReturnType<typeof limits>) => {
      const rect = node.getBoundingClientRect();
      return (rect.width > 0 || rect.height > 0) && rect.left >= region.left && rect.right <= region.right
        && rect.top >= region.top && rect.bottom <= region.bottom;
    };
    const matches = (region: ReturnType<typeof limits>) => candidates.filter(node => within(node, region)).map(node => node.dataset.slideShape!);
    const resultingSelection = (region: ReturnType<typeof limits>) => {
      const found = matches(region);
      return additive ? [...new Set([...prior, ...found])] : found;
    };
    trackPointer(start, signal, (event, paint) => {
      if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
      if (!moved) {
        if (start.isTrusted) workspace.setPointerCapture(start.pointerId);
        moved = true;
      }
      paint(() => {
        if (!marquee.isConnected) {
          paper.append(marquee);
          paper.dataset.slideMarqueeActive = '';
        }
        const frame = paper.getBoundingClientRect();
        const rect = limits(event, frame);
        marquee.style.left = (rect.left - frame.left) / frame.width * 100 + '%';
        marquee.style.top = (rect.top - frame.top) / frame.height * 100 + '%';
        marquee.style.width = (rect.right - rect.left) / frame.width * 100 + '%';
        marquee.style.height = (rect.bottom - rect.top) / frame.height * 100 + '%';
        const preview = new Set(resultingSelection(rect));
        for (const node of candidates) node.toggleAttribute('data-slide-marquee-candidate', preview.has(node.dataset.slideShape!));
      });
    }, event => {
      if (workspace.hasPointerCapture(start.pointerId)) workspace.releasePointerCapture(start.pointerId);
      marquee.remove();
      delete paper.dataset.slideMarqueeActive;
      for (const node of candidates) node.removeAttribute('data-slide-marquee-candidate');
      if (!event || !active()) return;
      if (!moved) { if (!additive) select([], true); return }
      select(resultingSelection(limits(event, paper.getBoundingClientRect())));
    });
  }, { signal });
  const arrows: Record<string, [number, number]> = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] };
  paper.addEventListener('keydown', event => {
    if (!active() || event.altKey || event.isComposing || paper.querySelector('[data-slide-cropping], [data-slide-point-edit]')
      || event.target instanceof Element && event.target.closest('input, textarea, select, button, a, [contenteditable=true], [data-slide-inline-editor]')) return;
    if (event.metaKey || event.ctrlKey) {
      if (event.shiftKey) return;
      if (event.key.toLowerCase() === 'd') {
        const ids = slideSelectionRoots(records(slide.elements), [...selection()]);
        if (!ids.length) return;
        event.preventDefault();
        event.stopPropagation();
        if (!event.repeat) duplicate(ids);
        return;
      }
      if (event.key.toLowerCase() !== 'a') return;
      const focused = event.target instanceof Element ? event.target.closest<HTMLElement>('[data-slide-shape]') : null;
      const scope = focused && slideParentGroup(focused) || paper;
      const objects = [...scope.querySelectorAll<HTMLElement>(':scope > [data-slide-shape]')];
      select(objects.map(node => node.dataset.slideShape!));
      event.preventDefault();
      event.stopPropagation();
      return;
    }
    const ids = [...new Set(selection())];
    if (!ids.length) return;
    const arrow = arrows[event.key];
    if (arrow) {
      const unit = emuPerPoint * (event.shiftKey ? 10 : 1);
      nudge(event, ids, arrow[0] * unit, arrow[1] * unit);
    } else if (event.key === 'Delete' || event.key === 'Backspace') {
      if (!event.repeat) erase(slideSelectionRoots(records(slide.elements), ids));
    }
    else if (event.key === 'Escape' && !paper.querySelector('[data-slide-table-tool]')) leave();
    else return;
    event.preventDefault();
    event.stopPropagation();
  }, { signal });
}

export type SlideResizeDirection = 'nw' | 'n' | 'ne' | 'e' | 'se' | 's' | 'sw' | 'w';
export const resizeDirections: SlideResizeDirection[] = ['nw', 'ne', 'se', 'sw', 'n', 'e', 's', 'w'];
export const resizePositions: Record<SlideResizeDirection, Caption> = {
  nw: ['左上', 'Top left'], n: ['上', 'Top'], ne: ['右上', 'Top right'], e: ['右', 'Right'],
  se: ['右下', 'Bottom right'], s: ['下', 'Bottom'], sw: ['左下', 'Bottom left'], w: ['左', 'Left'],
};
const resizeCursors = ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'];
export const resizeAxes = (direction: SlideResizeDirection) => ({
  x: direction.includes('e') ? 1 : direction.includes('w') ? -1 : 0,
  y: direction.includes('s') ? 1 : direction.includes('n') ? -1 : 0,
});

type SlideResize = { bounds: Bounds; flipHorizontal?: boolean; flipVertical?: boolean };

const slideAspectLocked = (shape: Fields) => object(shape.locks).noChangeAspect ?? (shape.type === 'image');

export function mountSlideResizeHandles(app: Workbench, node: HTMLElement, surface: HTMLElement, shape: Fields,
  signal: AbortSignal, commit: (resize: SlideResize) => Promise<void>,
  policy?: { minimum: () => { width: number; height: number }; label: Caption },
  measure?: (bounds:Bounds,signal:AbortSignal)=>Promise<unknown>): (() => void) | undefined {
  const locks = object(shape.locks);
  const before = slideShapeBounds(shape);
  if (locks.noResize || locks.noMove || !(before.width > 0 && before.height > 0)) return;
  const handles = element('div', 'office-slide-resize-handles');
  const corners = new Map<SlideResizeDirection, HTMLButtonElement>();
  const lockAspect = Boolean(slideAspectLocked(shape));
  let pending = false;
  const paragraphs = records(object(shape.textBody).paragraphs);
  const hasText = Boolean(stringValue(shape.text).trim()) || paragraphs.some(paragraph => records(paragraph.runs)
    .some(run => stringValue(run.text).trim() || run.field || run.math));
  const allowFlip = shape.type === 'shape' && !shape.textBox && !shape.placeholder && !hasText;
  const center = (key: SlideResizeDirection) => {
    const box = corners.get(key)!.getBoundingClientRect();
    return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
  };
  const syncHandles = () => {
    if (!handles.offsetWidth || !handles.offsetHeight) return;
    const positions = new Map(resizeDirections.map(direction => [direction, center(direction)]));
    const origin = positions.get('nw')!, right = positions.get('ne')!, bottom = positions.get('sw')!;
    const east = { x: right.x - origin.x, y: right.y - origin.y };
    const south = { x: bottom.x - origin.x, y: bottom.y - origin.y };
    const width = Math.hypot(east.x, east.y), height = Math.hypot(south.x, south.y);
    if (!width || !height) return;
    const upright = slidePointerCoordinates(node, surface).toString();
    const placed: { x: number; y: number }[] = [];
    const minimum = Math.min(width, height);
    const touch = surface.hasAttribute('data-slide-touch');
    const hitSize = Math.max(8, Math.min(touch ? 26 : 16, minimum / 2));
    for (const [direction, handle] of corners) {
      const { x, y } = resizeAxes(direction);
      const bearing = Math.atan2(x * east.y / width + y * south.y / height, x * east.x / width + y * south.x / height);
      const index = (Math.round(bearing / (Math.PI / 4)) + 4) % 4;
      handle.style.cursor = resizeCursors[index]!;
      handle.style.transform = upright;
      handle.style.setProperty('--slide-resize-hit-size', hitSize + 'px');
      const point = positions.get(direction)!;
      const spacing = touch ? Math.max(10, hitSize - 4) : 10;
      const covered = minimum < 14 || placed.some(other => Math.abs(point.x - other.x) < spacing && Math.abs(point.y - other.y) < spacing);
      handle.toggleAttribute('data-slide-overlapping', covered);
      if (!covered) placed.push(point);
    }
  };
  surface.addEventListener(slideTouchModeChanged, syncHandles, { signal });
  for (const direction of resizeDirections) {
    const handle = element('button', 'office-slide-resize-handle');
    handle.type = 'button';
    handle.setAttribute('aria-label', officeLabel(app, ['缩放 · ' + resizePositions[direction][0], 'Resize · ' + resizePositions[direction][1]]));
    handle.title = officeLabel(app, ['拖动调整尺寸。Shift 等比，Option/Alt 从中心缩放。',
      'Drag to resize. Hold Shift to keep the ratio or Option/Alt to resize from the center.']);
    if (policy) handle.title += ' ' + officeLabel(app, policy.label);
    handle.dataset.direction = direction;
    handle.tabIndex = -1;
    corners.set(direction, handle);
    handles.append(handle);
    handle.addEventListener('pointerdown', start => {
      if (pending || start.button !== 0) return;
      start.preventDefault();
      start.stopPropagation();
      const origin = center('nw'), east = center('ne'), south = center('sw');
      const horizontal = { x: east.x - origin.x, y: east.y - origin.y };
      const vertical = { x: south.x - origin.x, y: south.y - origin.y };
      const determinant = horizontal.x * vertical.y - horizontal.y * vertical.x;
      if (Math.abs(determinant) < 1) return;
      const angle = numeric(shape.rotation) * Math.PI / 180;
      const flipX = shape.flipHorizontal ? -1 : 1;
      const flipY = shape.flipVertical ? -1 : 1;
      const { x: xSign, y: ySign } = resizeAxes(direction);
      const initialStyle = [node.style.left, node.style.top, node.style.width, node.style.height];
      const initialTransform = node.style.transform;
      const toPercent = (value: number, axis: number) => value / (axis % 2 ? before.height : before.width) * parseFloat(initialStyle[axis % 2 + 2]!);
      const sheet = surface.getBoundingClientRect();
      const readout = slideGestureReadout(surface);
      const points = new Intl.NumberFormat(undefined, { maximumFractionDigits: 1 });
      const minimum = policy?.minimum() ?? { width: 1, height: 1 };
      const textBox = node.querySelector<HTMLElement>(':scope > .slide-text-box');
      const textPolicy = hasText && textBox ? officeLabel(app,
        (slideTextAutofits.find(([mode]) => mode === textBox.dataset.slideTextFit) ?? slideTextAutofits[0])[1]) : undefined;
      const reflow = () => {
        if (textPolicy) textBox?.dispatchEvent(new Event('slide-text-layout'));
        syncHandles();
      };
      let point = { x: 0, y: 0 };
      let draft = { width: before.width, height: before.height, shiftX: 0, shiftY: 0 };
      let segment = { at: point, size: draft, proportional: lockAspect || start.shiftKey, centered: start.altKey };
      let moved = false;
      const resize = (event: PointerEvent) => {
        const proportional = lockAspect || event.shiftKey;
        const centered = event.altKey;
        if (segment.proportional !== proportional || segment.centered !== centered) {
          segment = { at: point, size: draft, proportional, centered };
        }
        const paper = surface.getBoundingClientRect();
        const x = event.clientX - start.clientX - paper.left + sheet.left;
        const y = event.clientY - start.clientY - paper.top + sheet.top;
        point = {
          x: (x * vertical.y - y * vertical.x) / determinant * before.width,
          y: (horizontal.x * y - horizontal.y * x) / determinant * before.height,
        };
        const base = segment.size;
        const multiplier = centered ? 2 : 1;
        let signedWidth = base.width + (point.x - segment.at.x) * xSign * multiplier;
        let signedHeight = base.height + (point.y - segment.at.y) * ySign * multiplier;
        let limited = !allowFlip && (signedWidth < minimum.width || signedHeight < minimum.height);
        if (proportional) {
          const scaleX = signedWidth / base.width, scaleY = signedHeight / base.height;
          const scale = Math.abs(scaleX - 1) >= Math.abs(scaleY - 1) ? scaleX : scaleY;
          const ratioFloor = Math.max(minimum.width / Math.abs(base.width), minimum.height / Math.abs(base.height));
          const magnitude = allowFlip ? Math.abs(scale) : scale;
          limited = magnitude < ratioFloor;
          signedWidth = Math.sign(signedWidth || base.width) * Math.abs(base.width) * Math.max(magnitude, ratioFloor);
          signedHeight = Math.sign(signedHeight || base.height) * Math.abs(base.height) * Math.max(magnitude, ratioFloor);
        }
        const width = Math.max(minimum.width, Math.round(allowFlip ? Math.abs(signedWidth) : signedWidth));
        const height = Math.max(minimum.height, Math.round(allowFlip ? Math.abs(signedHeight) : signedHeight));
        const crossX = allowFlip && signedWidth < 0;
        const crossY = allowFlip && signedHeight < 0;
        const nextWidth = crossX ? -width : width;
        const nextHeight = crossY ? -height : height;
        const shiftX = base.shiftX + (centered ? 0 : (nextWidth - base.width) * xSign * flipX / 2);
        const shiftY = base.shiftY + (centered ? 0 : (nextHeight - base.height) * ySign * flipY / 2);
        draft = { width: nextWidth, height: nextHeight, shiftX, shiftY };
        return {
          bounds: {
            x: Math.round(before.x + Math.cos(angle) * shiftX - Math.sin(angle) * shiftY + (before.width - width) / 2),
            y: Math.round(before.y + Math.sin(angle) * shiftX + Math.cos(angle) * shiftY + (before.height - height) / 2),
            width, height,
          },
          crossX, crossY, limited,
        };
      };
      let measuring:AbortController|undefined;
      const paint = (next: ReturnType<typeof resize>) => {
        const { bounds, crossX, crossY } = next;
        node.style.left = parseFloat(initialStyle[0]!) + toPercent(bounds.x - before.x, 0) + '%';
        node.style.top = parseFloat(initialStyle[1]!) + toPercent(bounds.y - before.y, 1) + '%';
        node.style.width = toPercent(bounds.width, 0) + '%';
        node.style.height = toPercent(bounds.height, 1) + '%';
        node.style.transform = crossX || crossY ? `${initialTransform} scale(${crossX ? -1 : 1},${crossY ? -1 : 1})` : initialTransform;
        reflow();
      };
      const restore = () => {
        [node.style.left, node.style.top, node.style.width, node.style.height] = initialStyle as [string, string, string, string];
        node.style.transform = initialTransform;
        if (measure) textBox?.dispatchEvent(new CustomEvent('slide-resize-frame'));
        reflow();
      };
      // A resize grip may lose pending capture before Chromium dispatches
      // gotpointercapture. In that case no lostpointercapture is delivered.
      const dropped = () => moved && start.isTrusted && !handle.hasPointerCapture(start.pointerId);
      const cancel = trackPointer(start, signal, (event, preview) => {
        if (dropped()) { cancel?.(); return }
        if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
        if (!moved && start.isTrusted) handle.setPointerCapture(start.pointerId);
        moved = true;
        const next = resize(event);
        preview(() => {
          paint(next);
          const { width, height } = next.bounds;
          const display=()=>{
          const labels = [points.format(width / emuPerPoint) + ' × ' + points.format(height / emuPerPoint) + ' pt'];
          if (next.limited) labels.push(officeLabel(app, ['最小尺寸', 'Minimum size']));
          if (policy) labels.push(officeLabel(app, policy.label));
          if (textPolicy) labels.push(textPolicy);
          if (textBox?.hasAttribute('data-slide-text-clipped')) labels.push(officeLabel(app, ['文本被裁切', 'Text clipped']));
          readout.show(labels.join(' · '), event, next.limited);
          };
          if (!measure || !textBox) return display();
          measuring?.abort();
          measuring=new AbortController();
          const sample=AbortSignal.any([signal,measuring.signal]);
          void measure(next.bounds,sample).then(frame=>{
            if (sample.aborted) return;
            if (frame) textBox.dispatchEvent(new CustomEvent('slide-resize-frame',{detail:frame}));
            display();
          },()=>{ if (!sample.aborted) display() });
        });
      }, event => {
        measuring?.abort();
        if (dropped()) event = undefined;
        if (handle.hasPointerCapture(start.pointerId)) handle.releasePointerCapture(start.pointerId);
        readout.remove();
        if (!moved) return;
        if (start.isTrusted) suppressSlideGestureClick(start.pointerId);
        if (!event) { restore(); return }
        const next = resize(event);
        paint(next);
        pending = true;
        app.act(async () => {
          try {
            await commit({ bounds: next.bounds,
              ...(next.crossX ? { flipHorizontal: !shape.flipHorizontal } : {}),
              ...(next.crossY ? { flipVertical: !shape.flipVertical } : {}),
            });
          } finally {
            pending = false;
            if (!signal.aborted) restore();
          }
        });
      });
    }, { signal });
  }
  node.append(handles);
  const observer = new ResizeObserver(syncHandles);
  observer.observe(handles);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
  return syncHandles;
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
  const elbow = shape.type === 'connector' && /^bentConnector[345]$/u.test(geometry.preset ?? '');
  const existing = elbow ? Object.fromEntries(points.flatMap((_, index) => drawingShapeHandleAxes(geometry, width, height, index)
    .map(axis => [axis.name, axis.current]))) : {};
  const surface = node.closest<HTMLElement>('.slide-surface');
  const formatPoints = new Intl.NumberFormat(app.language, { maximumFractionDigits: 1 });
  for (const [index, point] of points.entries()) {
    const axes = drawingShapeHandleAxes(geometry,width,height,index);
    if (!axes.length) continue;
    const handle = element('button','office-slide-adjustment-handle');
    handle.type = 'button';
    handle.dataset.adjustmentHandle = String(index);
    const label = officeLabel(app, elbow ? ['调整折角', 'Adjust elbow'] : ['调整形状','Adjust shape']) + ' ' + (index + 1);
    handle.setAttribute('aria-label',label);
    handle.title = label;
    function place(target: Fields): void {
      handle.style.left = numeric(target.x) / width * 100 + '%';
      handle.style.top = numeric(target.y) / height * 100 + '%';
    }
    place(point);
    const axis = axes[0]!;
    const span = axis.axis === 'y' ? height : width;
    const minSegment = Math.min(8 * emuPerPoint, span / 3);
    const minGuide = Math.ceil(minSegment * 100_000 / span);
    const neighbors = geometry.preset === 'bentConnector5' && axis.name === 'adj1' ? [0, existing.adj3 ?? 50_000]
      : geometry.preset === 'bentConnector5' && axis.name === 'adj3' ? [existing.adj1 ?? 50_000, 100_000] : [0, 100_000];
    const permit = (position: number) => position >= axis.min && position <= axis.max
      && neighbors.every(at => Math.abs(position - at) >= minGuide);
    const edges = elbow ? neighbors.flatMap(value => [Math.floor(value - minGuide), Math.ceil(value + minGuide)]).filter(permit) : [];
    function update(local: { x: number; y: number }) {
      const values = solveDrawingShapeHandle(geometry, width, height, index, local);
      const requested = values[axis.name];
      let segmentLimited = false;
      if (elbow && requested !== undefined && !permit(requested)) {
        const nearest = edges.reduce<number | undefined>((best, value) =>
          best === undefined || Math.abs(value - requested) < Math.abs(best - requested) ? value : best, undefined);
        if (nearest !== undefined) {
          if (nearest === axis.current) delete values[axis.name];
          else values[axis.name] = nearest;
          segmentLimited = true;
        }
      }
      const adjusted = { ...geometry, adjustments: [...geometry.adjustments,
        ...Object.entries(values).map(([name, value]) => ({ name, formula: 'val ' + value }))] };
      const liveAxes = drawingShapeHandleAxes(adjusted, width, height, index);
      const minimum = liveAxes.some(value => Math.round(value.current) <= value.min);
      const maximum = liveAxes.some(value => Math.round(value.current) >= value.max);
      return { values, adjusted, segmentLimited, minimum, maximum };
    }
    function paint(adjusted: DrawingGeometrySource) {
      const updated = resolveDrawingShapeGeometry(adjusted, width, height);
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
      const readout = surface && slideGestureReadout(surface);
      let moved = false;
      trackPointer(start, signal, (move, preview) => {
        if (!moved && Math.hypot(move.clientX-start.clientX,move.clientY-start.clientY) < 2) return;
        moved = true;
        preview(() => {
          const { adjusted, segmentLimited, minimum, maximum } = update(local(move));
          paint(adjusted);
          const limited = segmentLimited || minimum || maximum;
          handle.toggleAttribute('data-slide-adjustment-limit', limited);
          if (elbow) {
            const points = `${formatPoints.format(minSegment / emuPerPoint)} pt`;
            const length = segmentLimited ? ['已达最短线段', 'Minimum segment reached'] as const : ['最短线段', 'Minimum segment'] as const;
            readout?.show(`${officeLabel(app, length)} ${points} · 90°`, move, limited);
          } else if (limited) {
            const bounds = minimum && maximum ? ['达到参数范围端点', 'Adjustment limits reached'] as const
              : minimum ? ['已达最小值', 'Minimum reached'] as const : ['已达最大值', 'Maximum reached'] as const;
            readout?.show(officeLabel(app, bounds), move, true);
          } else readout?.remove();
        });
      }, finish => {
        readout?.remove();
        handle.removeAttribute('data-slide-adjustment-limit');
        outlines.forEach((outline, at) => outline.setAttribute('d',sourcePaths[at]!));
        place(point);
        if (finish && moved) apply(update(local(finish)).values);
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
      }).values);
    }, { signal });
    handles.append(handle);
  }
  if (handles.childElementCount) node.append(handles);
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

export function mountSlideGeometry(app: Workbench, target: HTMLElement, slide: Fields, shapes: readonly Fields[],
  command: Handler, signal: AbortSignal): void {
  const [first] = shapes;
  if (!first) return;
  const shape = shapes.length === 1 ? first : undefined;
  const bounds = slideShapeBounds(first);
  const line = shape && (shape.type === 'connector' || isStraightDrawingLinePreset(object(shape.geometry).preset));
  if (shape && !(line ? bounds.width > 0 || bounds.height > 0 : bounds.width > 0 && bounds.height > 0)) return;
  const local = (caption: Caption) => officeLabel(app, caption);
  const locks = object(shape?.locks);
  const locked = Boolean(slideAspectLocked(first));
  const consistentLock = shapes.every(item => Boolean(slideAspectLocked(item)) === locked);
  const mixed = local(['混合值', 'Mixed']);
  const unitsPerDegree = 60_000;
  // OOXML coordinates are bounded by signed 32-bit point values, expressed in EMU.
  const minInt = -2_147_483_648, maxInt = 2_147_483_647;
  const group = element('div', 'office-slide-geometry-fields');
  const error = element('p', 'office-slide-number-error');
  error.setAttribute('role', 'status');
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
  const labels: [keyof Bounds | 'rotation', Caption, Caption][] = [
    ['x', ['左', 'Left'], ['左（pt）', 'Left (pt)']],
    ['y', ['上', 'Top'], ['上（pt）', 'Top (pt)']],
    ['width', ['宽', 'Width'], ['宽（pt）', 'Width (pt)']],
    ['height', ['高', 'Height'], ['高（pt）', 'Height (pt)']],
    ['rotation', ['角度（°）', 'Angle (°)'], ['角度（°）', 'Angle (°)']],
  ];
  const geometries = shapes.map(item => ({ ...slideShapeBounds(item), rotation: numeric(item.rotation) }));
  for (const [key, label, accessibleLabel] of labels) {
    const angle = key === 'rotation';
    const side = key === 'width' || key === 'height';
    const units = angle ? unitsPerDegree : emuPerPoint;
    const maximum = angle ? maxInt : maxInt * emuPerPoint;
    const canFlatten = line && !locked && ((key === 'width' && bounds.height > 0) || (key === 'height' && bounds.width > 0));
    const minimum = angle ? minInt : side ? (canFlatten ? 0 : 1) : minInt * emuPerPoint;
    const value = geometries[0]![key];
    const common = geometries.every(item => item[key] === value);
    const format = (raw: number) => String(Number((raw / units).toFixed(angle ? 6 : 5)));
    let committed = Math.round(angle ? value * units : value);
    let current = common ? format(committed) : '';
    let holding = false;
    const control = element('input');
    control.type = 'number';
    control.dir = 'ltr';
    control.step = 'any';
    control.min = String(minimum / units);
    control.max = String(maximum / units);
    control.value = current;
    control.readOnly = !shape;
    control.setAttribute('aria-label', local(accessibleLabel));
    if (!common) {
      control.placeholder = mixed;
      control.setAttribute('aria-description', mixed);
    }
    control.disabled = Boolean(angle ? locks.noRot : side ? locks.noResize || (line && locked && value === 0) : locks.noMove);
    if (control.disabled) control.title = local(angle ? ['对象旋转已锁定', 'Object rotation is locked']
      : side ? ['对象尺寸已锁定', 'Object size is locked']
      : ['对象位置已锁定', 'Object position is locked']);
    const announce = (message: string) => { error.textContent = local(accessibleLabel) + ' · ' + message };
    const commit = () => {
      if (!shape || holding || signal.aborted || control.disabled || !control.isConnected) return;
      if (control.value === current && !control.validity.badInput) return;
      const entered = Math.round(control.valueAsNumber * units);
      if (!Number.isFinite(entered)) {
        control.value = current;
        announce(local(['请输入数字', 'Enter a number']));
        return;
      }
      if (!Number.isSafeInteger(entered) || entered < minimum || entered > maximum) {
        control.value = current;
        announce(local([`请输入 ${format(minimum)} 至 ${format(maximum)} 之间的值`, `Enter a value from ${format(minimum)} to ${format(maximum)}`]));
        return;
      }
      if (side && locked) {
        const other = key === 'width' ? 'height' : 'width';
        const linked = line && bounds[other] === 0 ? 0 : Math.max(1, Math.round(bounds[other] * entered / bounds[key]));
        if (linked > maximum) {
          control.value = current;
          announce(local(['按当前宽高比计算的尺寸超出范围', 'The linked dimension exceeds the allowed range']));
          return;
        }
      }
      current = control.value = format(entered);
      error.textContent = '';
      if (entered === committed) return;
      committed = entered;
      control.blur();
      command({ kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: shape.id,
        transformProperty: key, value: angle ? entered / units : entered });
    };
    const step = (direction: number) => {
      const edited = Math.round(control.valueAsNumber * units);
      const next = Math.min(maximum, Math.max(minimum, (Number.isFinite(edited) ? edited : committed) + direction * units));
      control.value = format(next);
      error.textContent = '';
    };
    control.addEventListener('input', () => { error.textContent = '' });
    control.addEventListener('change', commit);
    control.addEventListener('blur', commit);
    control.addEventListener('keydown', event => {
      if (event.isComposing || event.altKey || event.metaKey || event.ctrlKey || control.readOnly) return;
      if (event.key === 'Enter' || event.key === 'Escape' || event.key === 'ArrowUp' || event.key === 'ArrowDown') {
        event.preventDefault();
        event.stopPropagation();
      }
      if (event.key === 'Escape') {
        control.value = current;
        error.textContent = '';
      } else if (event.key === 'Enter') {
        control.blur();
      } else if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
        step((event.key === 'ArrowUp' ? 1 : -1) * (event.shiftKey ? 10 : 1));
      }
    });
    const row = element('div', 'field office-slide-number-field');
    row.dataset.slideNumberField = key;
    control.id = 'slide-number-' + crypto.randomUUID();
    const caption = element('label', '', local(label));
    caption.htmlFor = control.id;
    const editor = element('div', 'office-slide-number-control');
    editor.append(control);
    if (shape) {
      const stepper = element('div', 'office-slide-number-steps');
      for (const direction of [1, -1]) {
        const label = (direction > 0 ? local(['增加', 'Increase']) : local(['减少', 'Decrease'])) + ' ' + local(accessibleLabel);
        const adjust = button(label, event => {
          if (event.detail !== 0 || holding) return;
          step(direction);
          commit();
        }, direction > 0 ? 'chevron-up' : 'chevron-down');
        adjust.dataset.slideNumberStep = direction > 0 ? 'up' : 'down';
        adjust.tabIndex = -1;
        adjust.disabled = control.disabled;
        adjust.addEventListener('pointerdown', start => {
          if (start.button !== 0 || holding || signal.aborted) return;
          start.preventDefault();
          control.focus({ preventScroll: true });
          if (!control.isConnected || signal.aborted) return;
          const original = control.value;
          const amount = direction * (start.shiftKey ? 10 : 1);
          holding = true;
          step(amount);
          let timer: number;
          const repeat = () => {
            if (!control.isConnected) { stop?.(); return }
            step(amount);
            timer = window.setTimeout(repeat, 80);
          };
          const stop = trackPointer(start, signal, () => {}, end => {
            window.clearTimeout(timer);
            holding = false;
            if (end) commit();
            else control.value = original;
          });
          timer = window.setTimeout(repeat, 380);
        });
        stepper.append(adjust);
      }
      editor.append(stepper);
    }
    row.append(caption, editor);
    if (angle) row.classList.add('office-slide-angle-field');
    (side ? size.fields : position.fields).append(row);
  }
  const lockIcon = consistentLock ? (locked ? 'lock' : 'lock-open') : 'minus';
  const ratio = button(local(['锁定宽高比', 'Lock aspect ratio']), () => {
    if (shape) command({
      kind: 'presentation.setShapeLocks', slideId: slide.id, shapeId: shape.id, locks: { noChangeAspect: !locked },
    });
  }, lockIcon);
  ratio.disabled = !shape;
  ratio.setAttribute('aria-pressed', consistentLock ? String(locked) : 'mixed');
  if (!consistentLock) ratio.setAttribute('aria-description', mixed);
  size.heading.append(ratio);
  group.append(error);
  target.append(group);
}
