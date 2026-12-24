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
import type { OfficeAnchor } from '@mokrew/contracts/references';
import { slideCanvasTextSelection } from './slide-canvas-text.js';
import type { createSlideSelection } from './slide-selection.js';

type Anchor = Extract<OfficeAnchor, { format: 'pptx' }>;
type Focus = Pick<ReturnType<typeof createSlideSelection>, 'capture' | 'restore'>;

export function createSlideReferences(focus: Focus) {
  function capture(target: Element): Anchor | undefined {
    const surface = target.closest<HTMLElement>('.slide-surface[data-document-page]');
    const slideId = surface?.dataset.slideId;
    if (!slideId) return;
    const clicked = target.closest<HTMLElement>('[data-slide-shape]');
    const clickedId = clicked?.dataset.slideShape;
    const selection = focus.capture();
    const selected = selection?.slideId === slideId && (!clickedId || selection.ids.includes(clickedId)) ? selection : undefined;
    const cellNode = target.closest<HTMLElement>('[data-slide-cell]') ?? undefined;
    const cell = cellNode?.dataset.slideCell ?? selected?.cell;
    const canvasRange = clicked && slideCanvasTextSelection(clicked, slideId, cellNode);
    const range = canvasRange ?? (selected?.range?.cellId === cell ? selected?.range : undefined);
    const ids = canvasRange ? [canvasRange.shapeId] : selected?.ids.length ? selected.ids : clickedId ? [clickedId] : [];
    if (!ids.length) return;
    return { format: 'pptx', slideId, shapes: ids, ...optionalField('cell', cell),
      ...(range ? { range: { shapeId: range.shapeId, start: range.start, end: range.end } } : {}) };
  }

  function reveal(anchor: Anchor): boolean {
    return focus.restore({ slideId: anchor.slideId, ids: anchor.shapes, ...optionalField('cell', anchor.cell),
      ...optionalField('range', anchor.range && { slideId: anchor.slideId, ...optionalField('cellId', anchor.cell), ...anchor.range }) });
  }

  return { capture, reveal };
}
