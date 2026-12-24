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
import { button, element } from '@mokrew/workbench/ui/elements';
import { stringValue, hasKey, numeric, object } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { slideShapeBounds } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import { slideGestureReadout, slidePointerCoordinates } from './slide-canvas-coordinates.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const handles = [
  ['left', 'top', ['裁剪左上角', 'Crop top left']], [null, 'top', ['裁剪上边', 'Crop top']],
  ['right', 'top', ['裁剪右上角', 'Crop top right']], ['right', null, ['裁剪右边', 'Crop right']],
  ['right', 'bottom', ['裁剪右下角', 'Crop bottom right']], [null, 'bottom', ['裁剪下边', 'Crop bottom']],
  ['left', 'bottom', ['裁剪左下角', 'Crop bottom left']], ['left', null, ['裁剪左边', 'Crop left']],
] as const;
const ratios = { '1:1': 1, '4:3': 4 / 3, '16:9': 16 / 9, '3:4': 3 / 4, '9:16': 9 / 16 };

type Box = { x: number; y: number; width: number; height: number };
type Edges = Record<'left' | 'right' | 'top' | 'bottom', number>;
type AnchorX = 'left' | 'right' | null;
type AnchorY = 'top' | 'bottom' | null;

const clamp = (value: number, minimum: number, maximum: number) => Math.min(maximum, Math.max(minimum, value));
const right = (box: Box) => box.x + box.width;
const bottom = (box: Box) => box.y + box.height;
const cropPercent = (pixels: number, dimension: number) => Math.round(pixels / dimension * 100_000) / 1000;

function sourceEdges(frame: Box, image: Box): Edges {
  return {
    left: cropPercent(frame.x - image.x, image.width), top: cropPercent(frame.y - image.y, image.height),
    right: cropPercent(right(image) - right(frame), image.width), bottom: cropPercent(bottom(image) - bottom(frame), image.height),
  };
}

function centeredBox(frame: Box, ratio: number, cover = false): Box {
  const size = cover ? Math.max : Math.min;
  const width = size(frame.width, frame.height * ratio);
  // Keep the constrained edge exact. Dividing a scaled height back by the
  // ratio can otherwise move a flush edge just inside the crop frame.
  const height = size(frame.height, frame.width / ratio);
  return { x: frame.x + (frame.width - width) / 2, y: frame.y + (frame.height - height) / 2, width, height };
}

function resizedCropFrame(frame: Box, image: Box, horizontal: AnchorX, vertical: AnchorY, dx: number, dy: number, ratio?: number): {
  box: Box; limited: boolean;
} {
  const minWidth = Math.max(1, Math.min(frame.width, image.width * .01));
  const minHeight = Math.max(1, Math.min(frame.height, image.height * .01));
  // Preserve existing padding from Fit, while keeping the visible part of the image within the crop.
  const limits = { left: Math.min(frame.x, image.x), top: Math.min(frame.y, image.y),
    right: Math.max(right(frame), right(image)), bottom: Math.max(bottom(frame), bottom(image)) };
  if (horizontal && vertical && ratio) {
    const x = horizontal === 'left' ? right(frame) : frame.x;
    const y = vertical === 'top' ? bottom(frame) : frame.y;
    const width = frame.width + (horizontal === 'left' ? -dx : dx);
    const height = frame.height + (vertical === 'top' ? -dy : dy);
    const maxWidth = Math.min(horizontal === 'left' ? x - limits.left : limits.right - x,
      (vertical === 'top' ? y - limits.top : limits.bottom - y) * ratio);
    const requiredWidth = Math.max(minWidth, minHeight * ratio,
      horizontal === 'left' ? x - right(image) + minWidth : image.x - x + minWidth,
      (vertical === 'top' ? y - bottom(image) + minHeight : image.y - y + minHeight) * ratio);
    const guess = Math.abs(dx) / frame.width >= Math.abs(dy) / frame.height ? width : height * ratio;
    const nextWidth = clamp(guess, Math.min(requiredWidth, maxWidth), maxWidth);
    const nextHeight = nextWidth / ratio;
    return { box: { x: horizontal === 'left' ? x - nextWidth : x, y: vertical === 'top' ? y - nextHeight : y,
      width: nextWidth, height: nextHeight }, limited: nextWidth !== guess };
  }
  const left = frame.x + (horizontal === 'left' ? dx : 0), top = frame.y + (vertical === 'top' ? dy : 0);
  const requestedRight = right(frame) + (horizontal === 'right' ? dx : 0);
  const requestedBottom = bottom(frame) + (vertical === 'bottom' ? dy : 0);
  const x = horizontal === 'left' ? clamp(left, limits.left, Math.min(right(frame), right(image)) - minWidth) : left;
  const y = vertical === 'top' ? clamp(top, limits.top, Math.min(bottom(frame), bottom(image)) - minHeight) : top;
  const endX = horizontal === 'right' ? clamp(requestedRight, Math.max(frame.x, image.x) + minWidth, limits.right) : requestedRight;
  const endY = vertical === 'bottom' ? clamp(requestedBottom, Math.max(frame.y, image.y) + minHeight, limits.bottom) : requestedBottom;
  return { box: { x, y, width: endX - x, height: endY - y },
    limited: x !== left || y !== top || endX !== requestedRight || endY !== requestedBottom };
}

export function startSlidePictureCrop(app: Workbench, node: HTMLElement, surface: HTMLElement, slide: Fields, shape: Fields,
  signal: AbortSignal, commit: (command: SlideCommand) => void): (() => void) | undefined {
  const image = node.querySelector<HTMLImageElement>('[data-slide-picture-source] > img');
  const locks = object(shape.locks);
  if (!image || locks.noCrop || locks.noSelect || signal.aborted) return;
  const old = object(shape.crop);
  const initial: Edges = { left: numeric(old.left), top: numeric(old.top), right: numeric(old.right), bottom: numeric(old.bottom) };
  const visibleWidth = 100 - initial.left - initial.right;
  const visibleHeight = 100 - initial.top - initial.bottom;
  const bounds = slideShapeBounds(shape);
  if (visibleWidth <= 0 || visibleHeight <= 0 || bounds.width <= 0 || bounds.height <= 0) return;
  const canResize = !locks.noMove && !locks.noResize;
  const originalFrame = { x: 0, y: 0, width: bounds.width, height: bounds.height };
  let frame = originalFrame;
  let picture = { x: -initial.left / visibleWidth * bounds.width, y: -initial.top / visibleHeight * bounds.height,
    width: 100 / visibleWidth * bounds.width, height: 100 / visibleHeight * bounds.height };

  const editing = new AbortController();
  const lifetime = AbortSignal.any([editing.signal, signal]);
  const local = (caption: Caption) => officeLabel(app, caption);
  const stage = element('div', 'office-slide-crop-stage');
  const art = element('div', 'office-slide-crop-art');
  const frameNode = element('div', 'office-slide-crop-box');
  const shade = element('div', 'office-slide-crop-shade');
  const source = image.ownerDocument.importNode(image, false);
  source.alt = '';
  source.draggable = false;
  const observeSource = new MutationObserver(() => {
    const src = image.getAttribute('src');
    if (src) source.src = src;
    else source.removeAttribute('src');
    updateOptions();
  });
  observeSource.observe(image, { attributes: true, attributeFilter: ['src'] });
  lifetime.addEventListener('abort', () => observeSource.disconnect(), { once: true });
  Object.assign(source.style, { width: '100%', height: '100%', left: '0', top: '0' });
  art.append(source, shade);
  stage.append(art, frameNode);
  stage.addEventListener('click', event => event.stopPropagation(), { signal: lifetime });
  frameNode.tabIndex = 0;
  frameNode.setAttribute('role', 'group');
  frameNode.setAttribute('aria-label', local(['裁剪范围', 'Crop frame']));
  node.append(stage);
  node.dataset.slideCropping = '';

  const toolbar = element('div', 'office-slide-quick-tools');
  toolbar.setAttribute('role', 'toolbar');
  toolbar.setAttribute('aria-label', local(['图片裁剪操作', 'Picture crop controls']));
  const options = element('select', 'office-select');
  options.setAttribute('aria-label', local(['裁剪比例和适应方式', 'Crop aspect ratio and fit']));
  const choice = (id: string, label: string) => {
    const item = element('option', '', label);
    item.value = id;
    options.append(item);
    return item;
  };
  choice('free', local(['自由比例', 'Free aspect ratio']));
  const original = choice('original', local(['原图比例', 'Original aspect ratio']));
  for (const ratio of Object.keys(ratios)) choice(ratio, ratio).disabled = !canResize;
  const fill = choice('fill', local(['填充', 'Fill']));
  const fit = choice('fit', local(['适应', 'Fit']));
  choice('reset', local(['重置裁剪', 'Reset crop']));
  const pictureRatio = () => image.naturalWidth / image.naturalHeight;
  const updateOptions = () => {
    const ratio = pictureRatio();
    fill.disabled = fit.disabled = !Number.isFinite(ratio) || ratio <= 0;
    original.disabled = fill.disabled || !canResize;
  };
  image.addEventListener('load', updateOptions, { signal: lifetime });
  image.addEventListener('error', updateOptions, { signal: lifetime });
  updateOptions();

  function place(element: HTMLElement, box: Box): void {
    Object.assign(element.style, {
      left: box.x / bounds.width * 100 + '%', top: box.y / bounds.height * 100 + '%',
      width: box.width / bounds.width * 100 + '%', height: box.height / bounds.height * 100 + '%',
    });
  }
  function paint(): void {
    place(frameNode, frame);
    place(art, picture);
    const crop = sourceEdges(frame, picture);
    const x = clamp(crop.left, 0, 100), y = clamp(crop.top, 0, 100);
    const endX = clamp(100 - crop.right, 0, 100), endY = clamp(100 - crop.bottom, 0, 100);
    shade.style.clipPath = 'polygon(evenodd, 0 0, 100% 0, 100% 100%, 0 100%, 0 0, '
      + x + '% ' + y + '%, ' + endX + '% ' + y + '%, ' + endX + '% ' + endY + '%, ' + x + '% ' + endY + '%, ' + x + '% ' + y + '%)';
  }
  function selectedRatio(): number | undefined {
    return options.value === 'original' ? pictureRatio() : hasKey(ratios, options.value) ? ratios[options.value] : undefined;
  }

  options.addEventListener('change', () => {
    if (dragging) return;
    const value = options.value;
    if (value === 'fill' || value === 'fit') {
      const ratio = pictureRatio();
      if (!Number.isFinite(ratio) || ratio <= 0) { options.value = 'free'; return }
      picture = centeredBox(frame, ratio, value === 'fill');
    }
    else if (value === 'reset') frame = picture = originalFrame;
    else {
      const ratio = selectedRatio();
      if (ratio && canResize) frame = centeredBox(frame, ratio);
    }
    paint();
  }, { signal: lifetime });

  const readout = slideGestureReadout(surface);
  let dragging = false;
  function drag(start: PointerEvent, target: HTMLElement, update: (x: number, y: number, event: PointerEvent) => boolean | void): void {
    if (start.button !== 0 || dragging) return;
    start.preventDefault();
    start.stopPropagation();
    target.focus({ preventScroll: true });
    if (start.isTrusted) target.setPointerCapture(start.pointerId);
    dragging = true;
    const beforeFrame = frame, beforePicture = picture, beforeOption = options.value;
    const basis = slidePointerCoordinates(node, surface);
    const width = Math.max(1, node.offsetWidth), height = Math.max(1, node.offsetHeight);
    const move = (event: PointerEvent) => {
      const offset = new DOMPoint(event.clientX - start.clientX, event.clientY - start.clientY, 0, 0).matrixTransform(basis);
      const limited = update(offset.x * bounds.width / width, offset.y * bounds.height / height, event) === true;
      paint();
      const size = Math.round(frame.width / 12700) + ' × ' + Math.round(frame.height / 12700) + ' pt';
      readout.show(limited ? size + ' · ' + local(['裁剪边界', 'Crop boundary']) : size, event, limited);
    };
    trackPointer(start, lifetime, (event, preview) => preview(() => move(event)), end => {
      dragging = false;
      if (!lifetime.aborted) {
        if (end) move(end);
        else {
          frame = beforeFrame;
          picture = beforePicture;
          options.value = beforeOption;
          paint();
        }
      }
      readout.remove();
      if (target.hasPointerCapture(start.pointerId)) target.releasePointerCapture(start.pointerId);
    });
  }
  function movePicture(from: Box, dx: number, dy: number): void {
    const x = right(frame) - from.width, y = bottom(frame) - from.height;
    picture = { ...from,
      x: clamp(from.x + dx, Math.min(x, frame.x), Math.max(x, frame.x)),
      y: clamp(from.y + dy, Math.min(y, frame.y), Math.max(y, frame.y)),
    };
    if (options.value === 'fill' || options.value === 'fit' || options.value === 'reset') options.value = 'free';
  }
  frameNode.addEventListener('pointerdown', start => {
    if (start.target !== frameNode) return;
    const from = picture;
    drag(start, frameNode, (dx, dy) => movePicture(from, dx, dy));
  }, { signal: lifetime });
  frameNode.addEventListener('keydown', event => {
    if (event.target !== frameNode || dragging) return;
    const x = Number(event.key === 'ArrowRight') - Number(event.key === 'ArrowLeft');
    const y = Number(event.key === 'ArrowDown') - Number(event.key === 'ArrowUp');
    if (!x && !y) return;
    event.preventDefault();
    event.stopPropagation();
    const step = event.shiftKey ? .05 : .005;
    movePicture(picture, x * picture.width * step, y * picture.height * step);
    paint();
  }, { signal: lifetime });

  if (canResize) for (const [horizontal, vertical, caption] of handles) {
    const handle = element('button', 'office-slide-crop-handle');
    handle.type = 'button';
    handle.setAttribute('aria-label', local(caption));
    handle.dataset.x = horizontal ?? 'center';
    handle.dataset.y = vertical ?? 'center';
    frameNode.append(handle);
    function adjust(before: Box, dx: number, dy: number, ratio?: number): boolean {
      const { box, limited } = resizedCropFrame(before, picture, horizontal, vertical, dx, dy, ratio);
      frame = box;
      if (!horizontal || !vertical || !selectedRatio()) options.value = 'free';
      return limited;
    }
    handle.addEventListener('pointerdown', start => {
      const before = frame;
      const preset = selectedRatio();
      drag(start, handle, (dx, dy, event) => adjust(before, dx, dy, preset ?? (event.shiftKey ? before.width / before.height : undefined)));
    }, { signal: lifetime });
    handle.addEventListener('keydown', event => {
      const x = Number(event.key === 'ArrowRight') - Number(event.key === 'ArrowLeft');
      const y = Number(event.key === 'ArrowDown') - Number(event.key === 'ArrowUp');
      if (dragging || !x && !y) return;
      event.preventDefault();
      event.stopPropagation();
      const step = event.shiftKey ? .05 : .005;
      adjust(frame, x * picture.width * step, y * picture.height * step, selectedRatio());
      paint();
    }, { signal: lifetime });
  }

  function apply(): void {
    if (dragging) return;
    const crop = sourceEdges(frame, picture);
    const frameChanged = (['x','y','width','height'] as const).some(field => Math.round(frame[field]) !== Math.round(originalFrame[field]));
    close();
    if (!frameChanged && (['left','right','top','bottom'] as const).every(side => crop[side] === initial[side])) return;
    commit({ kind: 'presentation.setImageCrop', slideId: stringValue(slide.id), shapeId: stringValue(shape.id), crop,
      ...(frameChanged ? { frame } : {}) });
  }
  const confirm = button(local(['应用裁剪', 'Apply crop']), apply, 'check');
  const cancel = button(local(['取消裁剪', 'Cancel crop']), () => close(), 'x');
  confirm.title = local(['应用裁剪', 'Apply crop']);
  cancel.title = local(['取消裁剪', 'Cancel crop']);
  toolbar.append(options, confirm, cancel);
  paint();
  const close = app.popups.toolbar(() => node.isConnected ? node.getBoundingClientRect() : undefined, toolbar, () => {
    const focused = node.ownerDocument.activeElement;
    const restore = focused && (stage.contains(focused) || toolbar.contains(focused));
    editing.abort();
    stage.remove();
    delete node.dataset.slideCropping;
    if (restore && !signal.aborted && node.isConnected) node.focus({ preventScroll: true });
  }, node);
  signal.addEventListener('abort', close, { once: true, signal: editing.signal });
  if (!stage.isConnected) return close;
  frameNode.focus({ preventScroll: true });
  stage.addEventListener('keydown', event => {
    if (event.key !== 'Enter') return;
    event.preventDefault();
    event.stopPropagation();
    apply();
  }, { signal: lifetime });
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape') return;
    event.preventDefault();
    event.stopImmediatePropagation();
    close();
  }, { capture: true, signal: lifetime });
  return close;
}
