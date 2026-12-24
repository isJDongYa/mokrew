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
import type { WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { numeric, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import { fitDrawingLine, isDrawingLinePreset, snapDrawingLineEndpoint } from '@mokrew/document/drawing/drawing-line';
import { wordFragmentStart } from './word/render/word-paragraph-flow.js';

type Point = { clientX: number; clientY: number; shiftKey?: boolean };
type Anchor = string | { paragraphId: string; offset: number } | { canvasId: string };
type Box = { left: number; top: number; width: number; height: number; direction?: { flipH: boolean; flipV: boolean } };
type Bounds = Pick<DOMRect, 'left' | 'right' | 'top' | 'bottom'>;
type PlacedDrawing = WordCommand<'word.insertShape' | 'word.insertImage' | 'word.insertWordArt' | 'word.insertCanvas'>;
export type WordPlacementDrawing = PlacedDrawing | { kind:'word.insertTable'; name:string };
type Placement = { editInsertedTextBox: boolean; selectPlacedDrawing: boolean; command: WordCommand<'word.insertShape' | 'word.insertImage' | 'word.insertWordArt' | 'word.insertCanvas' | 'word.insertTextBox'> };

type PlacementTool = {
  root: HTMLElement;
  controller: AbortController;
  viewSignal: AbortSignal;
  vertical: boolean;
  drawing?: WordPlacementDrawing;
  mode: string;
  repeat: boolean;
  preview(host: HTMLElement, geometry: string, signal: AbortSignal, tail: string): (width: number, height: number) => void;
  table(afterParagraphId: string, columnWidth: number, rowHeight: number, indent: number): void;
  label(caption: Caption): string;
  anchorAt(x: number, y: number): HTMLElement | undefined;
  commit(change: Placement): void;
};

export function wordAnchorParagraphAt(root: HTMLElement, paragraphs: ReadonlyMap<string, Fields>, x: number, y: number) {
  return root.ownerDocument.elementsFromPoint(x, y).map(node => node.closest<HTMLElement>('[data-paragraph]'))
    .find((node): node is HTMLElement => !!node && root.contains(node) && paragraphs.has(node.dataset.paragraph ?? ''));
}

// The page may be zoomed. Keep the preview in viewport pixels and commit in page points.
export function wordPlacementBox(bounds: Bounds, factor: number, start: Point, end: Point, drawing?: WordPlacementDrawing): Box {
  const clampX = (value: number) => Math.max(bounds.left, Math.min(bounds.right, value));
  const clampY = (value: number) => Math.max(bounds.top, Math.min(bounds.bottom, value));
  const origin = { x: clampX(start.clientX), y: clampY(start.clientY) };
  let x = clampX(end.clientX), y = clampY(end.clientY);
  if (drawing?.kind === 'word.insertShape' && isDrawingLinePreset(drawing.geometry)) {
    if (end.shiftKey) {
      const snapped = snapDrawingLineEndpoint(origin, { x, y });
      x = clampX(snapped.x);
      y = clampY(snapped.y);
    }
    const units = factor * 10;
    const fit = fitDrawingLine({ x: origin.x * units, y: origin.y * units }, { x: x * units, y: y * units },
      drawing.geometry === 'lineInv');
    return {
      left: Math.min(origin.x, x), top: Math.min(origin.y, y),
      width: fit.bounds.width / units, height: fit.bounds.height / units,
      direction: { flipH: fit.flipHorizontal, flipV: fit.flipVertical },
    };
  }
  if (end.shiftKey && drawing?.kind === 'word.insertShape') {
    const dx = x - origin.x, dy = y - origin.y;
    const side = Math.min(Math.max(Math.abs(dx), Math.abs(dy)),
      dx < 0 ? origin.x - bounds.left : bounds.right - origin.x,
      dy < 0 ? origin.y - bounds.top : bounds.bottom - origin.y);
    x = origin.x + (dx < 0 ? -side : side);
    y = origin.y + (dy < 0 ? -side : side);
  }
  const minimum = (drawing?.kind === 'word.insertImage' ? 1 : 24) / factor;
  return {
    left: Math.min(origin.x, x), top: Math.min(origin.y, y),
    width: Math.max(minimum, Math.abs(x - origin.x)), height: Math.max(minimum, Math.abs(y - origin.y)),
  };
}

export function wordPlacementChange(bounds: Bounds, factor: number, start: Point, end: Point | undefined,
  anchor: Anchor, vertical: boolean, drawing?: PlacedDrawing, repeat = false): Placement {
  const target: Box = end ? wordPlacementBox(bounds, factor, start, end, drawing) : {
    left: start.clientX, top: start.clientY, width: (numeric(drawing?.width) || (vertical ? 64 : 180)) / factor,
    height: (numeric(drawing?.height) || (vertical ? 180 : 64)) / factor,
  };
  return {
    editInsertedTextBox: !drawing,
    selectPlacedDrawing: !!drawing && !repeat && (typeof anchor === 'string' || !('canvasId' in anchor)),
    command: {
      ...(drawing ?? { kind: 'word.insertTextBox', direction: vertical ? 'eaVert' : 'horz' }),
      ...(typeof anchor === 'string' ? { afterParagraphId: anchor } : anchor), ...target.direction, placement: 'floating',
      horizontalOffset: Math.max(0, (target.left - bounds.left) * factor),
      verticalOffset: Math.max(0, (target.top - bounds.top) * factor),
      width: Math.min(1200, target.width * factor), height: Math.min(1200, target.height * factor),
    },
  };
}

export function beginWordPlacement({ root, controller, viewSignal, vertical, drawing, mode, repeat,
  preview, table, label, anchorAt, commit }: PlacementTool): void {
  if (viewSignal.aborted) {
    controller.abort();
    return;
  }
  const { signal } = controller;
  const ghost = element('div', 'word-text-box-placement');
  root.dataset.wordPlaceTextBox = mode;
  ghost.textContent = drawing ? stringValue('text' in drawing ? drawing.text ?? drawing.name : 'name' in drawing ? drawing.name : undefined) : vertical ? label(['竖排', 'Vertical']) : label(['横排', 'Horizontal']);
  const shape = drawing?.kind === 'word.insertShape';
  const picture = drawing?.kind === 'word.insertImage';
  const paint = shape ? preview(ghost, stringValue(drawing.geometry), signal, stringValue(drawing.tailEnd)) : undefined;
  if (shape) ghost.dataset.geometry = stringValue(drawing.geometry);
  if (repeat) root.dataset.wordRepeatShape = shape ? stringValue(drawing.geometry) : '';
  if (picture) {
    const img = element('img');
    img.src = 'data:' + stringValue(drawing.mimeType) + ';base64,' + stringValue(drawing.base64);
    ghost.append(img);
  }
  if (vertical) ghost.style.writingMode = 'vertical-rl';
  viewSignal.addEventListener('abort', () => controller.abort(), { once: true, signal });
  signal.addEventListener('abort', () => {
    ghost.remove();
    delete root.dataset.wordPlaceTextBox;
    delete root.dataset.wordRepeatShape;
  }, { once: true });
  window.addEventListener('blur', () => controller.abort(), { signal });
  window.addEventListener('pointerdown', event => {
    if (event.target instanceof Element && !root.contains(event.target)
      && !event.target.closest('[data-word-insert-text-box]')) controller.abort();
  }, { signal, capture: true });
  window.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopPropagation();
    controller.abort();
  }, { signal, capture: true });
  let tracking = false;
  root.addEventListener('pointerdown', start => {
    if (tracking || start.button !== 0 || !(start.target instanceof Element)) return;
    const page = start.target.closest<HTMLElement>('.office-page');
    const canvas = shape ? start.target.closest<HTMLElement>('[data-word-canvas][data-word-group-member]') : null;
    const owner = page && (anchorAt(start.clientX, start.clientY) ?? page.querySelector<HTMLElement>('p[data-paragraph]'));
    const afterParagraphId = owner?.dataset.paragraph;
    if (!page || !owner || !afterParagraphId || !page.contains(owner) || !canvas && owner.closest('table')) return;
    const bounds = page.getBoundingClientRect();
    if (!bounds.width || !page.offsetWidth) return;
    // A dragged picture belongs to the release page. Clip both endpoints in
    // that page's coordinate system, even if it has a different zoom.
    const surface = (point: Point) => {
      const over = picture && page.ownerDocument.elementFromPoint(point.clientX, point.clientY)?.closest<HTMLElement>('.office-page');
      const paper = over && root.contains(over) ? over : page;
      const region = (canvas ?? paper).getBoundingClientRect();
      const width = canvas ? bounds.width : region.width;
      if (!width || !paper.offsetWidth) return;
      return { paper, region, factor: .75 * paper.offsetWidth / width };
    };
    tracking = true;
    start.preventDefault();
    start.stopImmediatePropagation();
    let placed = false;
    let captureLost = 0;
    window.addEventListener('pointermove', event => {
      if (event.pointerId !== start.pointerId) return;
      if (!placed) {
        if (Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 4) return;
        placed = true;
        page.setPointerCapture(start.pointerId);
        root.append(ghost);
      }
      event.preventDefault();
      event.stopPropagation();
      const area = surface(event);
      if (!area) return;
      const target = wordPlacementBox(area.region, area.factor, start, event, drawing);
      paint?.(target.width * area.factor, target.height * area.factor);
      if (target.direction) ghost.style.transform = 'scale(' + (target.direction.flipH ? -1 : 1) + ',' + (target.direction.flipV ? -1 : 1) + ')';
      Object.assign(ghost.style, { left: target.left + 'px', top: target.top + 'px',
        width: target.width + 'px', height: target.height + 'px' });
    }, { signal, capture: true });
    window.addEventListener('pointerup', event => {
      if (event.pointerId !== start.pointerId) return;
      event.preventDefault();
      event.stopPropagation();
      const area = surface(placed ? event : start);
      controller.abort();
      if (!area) return;
      const { paper, region, factor } = area;
      if (drawing?.kind === 'word.insertTable') {
        if (!placed) return;
        const box = wordPlacementBox(region, factor, start, event, drawing);
        table(afterParagraphId, Math.min(1584, box.width * factor), Math.min(1584, box.height * factor),
          Math.max(0, (box.left - owner.getBoundingClientRect().left) * factor));
        return;
      }
      const anchor = paper === page ? owner : anchorAt(event.clientX, event.clientY)
        ?? paper.querySelector<HTMLElement>('p[data-paragraph]');
      if (!anchor?.dataset.paragraph || !paper.contains(anchor) || !canvas && anchor.closest('table')) return;
      const canvasId = canvas?.dataset.wordGroupMember;
      const address = canvasId ? { canvasId }
        : picture ? { paragraphId: anchor.dataset.paragraph, offset: wordFragmentStart(anchor) } : afterParagraphId;
      commit(wordPlacementChange(region, factor, start, placed ? event : undefined, address, vertical, drawing, repeat));
    }, { signal, capture: true });
    root.addEventListener('pointercancel', event => {
      if (event.pointerId === start.pointerId) controller.abort();
    }, { signal });
    page.addEventListener('lostpointercapture', event => {
      if (event.target !== page || event.pointerId !== start.pointerId) return;
      // Some desktop input paths release capture immediately before delivering pointerup.
      captureLost = requestAnimationFrame(() => controller.abort());
    }, { signal });
    signal.addEventListener('abort', () => {
      cancelAnimationFrame(captureLost);
      if (page.hasPointerCapture(start.pointerId)) page.releasePointerCapture(start.pointerId);
    }, { once: true });
  }, { signal, capture: true });
}
