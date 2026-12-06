import type { PptxPresentationSnapshot } from '../ast/model.js';
import {
  childDrawingFrame, convertDrawingPoint, pageFrame, type DrawingBounds, type DrawingFrame, type DrawingTransform,
} from './drawingFrame.js';

type Shape = DrawingTransform & {
  readonly id: string;
  readonly hidden?: boolean;
  readonly locks?: { readonly noMove?: boolean; readonly noSelect?: boolean };
  readonly childBounds?: DrawingBounds;
  readonly children?: readonly Shape[];
};
type Slide = { readonly id: string; readonly elements: readonly Shape[] };
type Nudge = { readonly slideId: unknown; readonly shapeIds: unknown; readonly dx: unknown; readonly dy: unknown };
type ShapeMove = { kind: 'presentation.setShapeTransform'; slideId: string; shapeId: string; bounds: DrawingBounds };

export function pptxShapeNudges(ast: PptxPresentationSnapshot<{ slides: readonly Slide[] }>, command: Nudge): ShapeMove[] {
  const { slideId, shapeIds, dx, dy } = command;
  const slide = ast.presentation.slides.find(item => item.id === slideId);
  if (!slide) throw new Error('PPTX nudge slide was not found');
  if (!Array.isArray(shapeIds) || shapeIds.length > 1_000 || shapeIds.some(id => typeof id !== 'string')) {
    throw new TypeError('PPTX nudge requires an array of drawing IDs');
  }
  if (typeof dx !== 'number' || typeof dy !== 'number' || !Number.isSafeInteger(dx) || !Number.isSafeInteger(dy)) {
    throw new TypeError('PPTX nudge requires integral slide-space offsets');
  }
  const delta = { x: dx, y: dy };
  const selected = new Set<string>(shapeIds);
  const moves: ShapeMove[] = [];
  const nativeSlideId = slide.id;
  function visit(shapes: readonly Shape[], frame: DrawingFrame): void {
    for (const shape of shapes) {
      if (shape.hidden) continue;
      if (!selected.has(shape.id)) {
        if (shape.children) visit(shape.children, childDrawingFrame(frame, shape.id, shape, shape.childBounds));
        continue;
      }
      if (shape.locks?.noMove || shape.locks?.noSelect || !shape.bounds.width || !shape.bounds.height) continue;
      const first = convertDrawingPoint({ x: 0, y: 0 }, pageFrame, frame);
      const last = convertDrawingPoint(delta, pageFrame, frame);
      if (!first || !last) continue;
      const x = shape.bounds.x + Math.round(last.x - first.x);
      const y = shape.bounds.y + Math.round(last.y - first.y);
      moves.push({ kind: 'presentation.setShapeTransform', slideId: nativeSlideId,
        shapeId: shape.id, bounds: { ...shape.bounds, x, y } });
    }
  }
  visit(slide.elements, pageFrame);
  return moves;
}
