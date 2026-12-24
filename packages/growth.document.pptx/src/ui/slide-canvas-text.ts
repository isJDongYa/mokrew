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
import { optionalField } from '@mokrew/contracts/field-values';
import type { SlideTextRange } from './slide-text-drafts.js';

export function slideCanvasTextSelection(shape: HTMLElement, slideId: string, cell?: HTMLElement): SlideTextRange | undefined {
  const selection = window.getSelection();
  if (!selection?.rangeCount || selection.isCollapsed || !shape.dataset.slideShape) return;
  const selected = selection.getRangeAt(0);
  const owner = cell ?? shape.querySelector(':scope > .slide-text-box');
  if (!owner?.contains(selected.startContainer) || !owner.contains(selected.endContainer)) return;
  const start = slideTextOffset(shape, selected.startContainer, selected.startOffset);
  const end = slideTextOffset(shape, selected.endContainer, selected.endOffset);
  if (start === undefined || end === undefined || end <= start) return;
  return { slideId, shapeId: shape.dataset.slideShape, ...optionalField('cellId', cell?.dataset.slideCell), start, end };
}
export function slideTextOffset(shape: HTMLElement, node: Node, offset: number): number | undefined {
  const run = (node instanceof Element ? node : node.parentElement)?.closest<HTMLElement>('[data-slide-text-offset]');
  if (!run || run.closest('[data-slide-shape]') !== shape) return;
  const length = Number(run.dataset.slideTextLength);
  if (!Number.isSafeInteger(length) || length !== run.textContent?.length) return;
  const prefix = window.document.createRange();
  prefix.setStart(run, 0);
  prefix.setEnd(node, offset);
  const origin = Number(run.dataset.slideTextOffset);
  if (!Number.isSafeInteger(origin) || origin < 0) return;
  return origin + prefix.toString().length;
}

export function sameSlideTextRange(left: SlideTextRange | undefined, right: SlideTextRange | undefined): boolean {
  return left === right || Boolean(left && right && left.slideId === right.slideId && left.shapeId === right.shapeId
    && left.cellId === right.cellId && left.start === right.start && left.end === right.end);
}
