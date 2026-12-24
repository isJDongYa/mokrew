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
import { optionalField, strings, isList } from '@mokrew/contracts/field-values';
import { isStraightDrawingLinePreset } from '@mokrew/document/drawing/drawing-line';
import type { PptxPresentationSnapshot } from '../ast/model.js';
import {
  childDrawingFrame, convertDrawingPoint, pageFrame, type DrawingBounds, type DrawingFrame, type DrawingTransform,
} from './drawingFrame.js';

type Shape = DrawingTransform & {
  readonly id: string;
  readonly type?: string;
  readonly geometry?: { readonly preset?: string };
  readonly hidden?: boolean;
  readonly locks?: { readonly noMove?: boolean; readonly noSelect?: boolean };
  readonly childBounds?: DrawingBounds;
  readonly children?: readonly Shape[];
};
type Slide = { readonly id: string; readonly elements: readonly Shape[] };
type Nudge = { readonly slideId: unknown; readonly shapeIds: unknown; readonly dx: unknown; readonly dy: unknown };
type ShapeMove = { kind: 'presentation.setShapeTransform'; slideId: string; shapeId: string; bounds: DrawingBounds };
type Placement = { shapeId: string; parentId?: string; bounds: DrawingBounds };

export function pptxShapeNudges(ast: PptxPresentationSnapshot<{ slides: readonly Slide[] }>, command: Nudge): ShapeMove[] {
  const { slide, placements } = drawingPlacements(ast, command, false);
  return placements.map(({ shapeId, bounds }) => ({ kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId, bounds }));
}

// Translation is an all-or-nothing edit. Unlike a keyboard nudge, a selected
// locked, hidden, absent or overlapping descendant cannot be silently skipped.
export function pptxNestedShapeTranslation(ast: PptxPresentationSnapshot<{ slides: readonly Slide[] }>,
  command: { slideId: unknown; shapeIds: unknown; deltaX: unknown; deltaY: unknown }): ShapeMove[] | undefined {
  const { slideId, shapeIds, deltaX: dx, deltaY: dy } = command;
  if (!isList(shapeIds)) return;
  const slide = ast.presentation.slides.find(item => item.id === slideId);
  if (!slide) return;
  const top = new Set(slide.elements.map(item => item.id));
  if (shapeIds.every(id => typeof id === 'string' && top.has(id))) return;
  const selected = new Set(shapeIds);
  if (shapeIds.length < 2 || selected.size !== shapeIds.length || !dx && !dy) {
    throw new TypeError('PPTX translation requires multiple distinct targets and a non-zero slide offset');
  }
  const moves = pptxShapeNudges(ast, { slideId, shapeIds, dx, dy });
  if (moves.length !== selected.size || moves.some(move => !selected.delete(move.shapeId))) {
    throw new Error('PPTX translation includes a missing, locked, hidden or overlapping target');
  }
  return moves;
}

export function pptxShapeCopyPlacements(ast: PptxPresentationSnapshot<{ slides: readonly Slide[] }>, command: Nudge): Placement[] {
  return drawingPlacements(ast, command, true).placements;
}

function drawingPlacements(ast: PptxPresentationSnapshot<{ slides: readonly Slide[] }>, command: Nudge, copying: boolean) {
  const { slideId, shapeIds, dx, dy } = command;
  const slide = ast.presentation.slides.find(item => item.id === slideId);
  if (!slide) throw new Error('PPTX drawing slide was not found');
  if (!strings(shapeIds) || shapeIds.length > (copying ? 500 : 1_000)) {
    throw new TypeError('PPTX drawing offset requires an array of drawing IDs');
  }
  if (typeof dx !== 'number' || typeof dy !== 'number' || !Number.isSafeInteger(dx) || !Number.isSafeInteger(dy)) {
    throw new TypeError('PPTX drawing offset requires integral slide-space offsets');
  }
  const delta = { x: dx, y: dy };
  const selected = new Set<string>(shapeIds);
  const placements: Placement[] = [];
  function visit(shapes: readonly Shape[], frame: DrawingFrame): void {
    for (const shape of shapes) {
      if (shape.hidden) continue;
      if (!selected.has(shape.id)) {
        if (shape.children) visit(shape.children, childDrawingFrame(frame, shape.id, shape, shape.childBounds));
        continue;
      }
      if (shape.locks?.noSelect || (!copying && shape.locks?.noMove)) continue;
      const { width, height } = shape.bounds;
      const line = shape.type === 'connector' || isStraightDrawingLinePreset(shape.geometry?.preset);
      if (line ? !width && !height : !width || !height) continue;
      const first = convertDrawingPoint({ x: 0, y: 0 }, pageFrame, frame);
      const last = convertDrawingPoint(delta, pageFrame, frame);
      if (!first || !last) continue;
      const x = shape.bounds.x + Math.round(last.x - first.x);
      const y = shape.bounds.y + Math.round(last.y - first.y);
      placements.push({ shapeId: shape.id, ...optionalField('parentId', frame.group), bounds: { ...shape.bounds, x, y } });
    }
  }
  visit(slide.elements, pageFrame);
  return { slide, placements };
}
