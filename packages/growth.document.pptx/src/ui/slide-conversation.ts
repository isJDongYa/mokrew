import type { OfficeAnchor } from '@mokrew/contracts/references';
import { slideCanvasTextSelection } from './slide-canvas-text.js';
import type { createSlideSelection } from './slide-selection.js';

type Anchor = Extract<OfficeAnchor, { format: 'pptx' }>;
type Focus = ReturnType<typeof createSlideSelection>;

export function slideConversationAnchor(target: Element, slideFocus: Pick<Focus, 'capture'>): Anchor | undefined {
  const surface = target.closest<HTMLElement>('.slide-surface[data-document-page]');
  const slideId = surface?.dataset.slideId;
  if (!slideId) return;
  const clicked = target.closest<HTMLElement>('[data-slide-shape]');
  const clickedId = clicked?.dataset.slideShape;
  const selection = slideFocus.capture();
  const selected = selection?.slideId === slideId && (!clickedId || selection.ids.includes(clickedId)) ? selection : undefined;
  const cellNode = target.closest<HTMLElement>('[data-slide-cell]') ?? undefined;
  const cell = cellNode?.dataset.slideCell ?? selected?.cell;
  const canvasRange = clicked && slideCanvasTextSelection(clicked, slideId, cellNode);
  const range = canvasRange ?? (selected?.range?.cellId === cell ? selected?.range : undefined);
  const ids = canvasRange ? [canvasRange.shapeId] : selected?.ids.length ? selected.ids : clickedId ? [clickedId] : [];
  if (!ids.length) return;
  return { format: 'pptx', slideId, shapes: ids, cell,
    ...(range ? { range: { shapeId: range.shapeId, start: range.start, end: range.end } } : {}) };
}

export function revealSlideAnchor(anchor: Anchor, focus: Pick<Focus, 'restore'>): boolean {
  return focus.restore({ slideId: anchor.slideId, ids: anchor.shapes, cell: anchor.cell,
    range: anchor.range && { slideId: anchor.slideId, cellId: anchor.cell, ...anchor.range } });
}
