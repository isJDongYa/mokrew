import type { PptxPresentationSnapshot } from '../ast/model.js';
import {
  childDrawingFrame, convertDrawingPoint, isInDrawingGroup, pageFrame, pointInParent,
  type DrawingBounds, type DrawingFrame, type DrawingPoint, type DrawingTransform,
} from './drawingFrame.js';
import { applyPptxAstCommand } from './presentationMutations.js';

type Connection = { shapeId: string; index: number };
type Model = DrawingTransform & {
  id: string;
  type: string;
  locks?: Record<string, boolean>;
  geometry?: { connections?: readonly DrawingPoint[] };
  startConnection?: Connection;
  endConnection?: Connection;
  children?: readonly Model[];
  childBounds?: DrawingBounds;
};
type Command = { slideId: string; shapeId: string; kind: string; startConnection?: Connection | null; endConnection?: Connection | null };
type Ast = PptxPresentationSnapshot<{ slides: readonly Slide[] }>;
type Slide = { id: string; partPath: string; elements: readonly Model[] };
type Location = { shape: Model; frame: DrawingFrame };

function drawingLocations(elements: readonly Model[], frame = pageFrame, locations = new Map<string, Location>()): Map<string, Location> {
  for (const shape of elements) {
    locations.set(shape.id, { shape, frame });
    if (shape.children) drawingLocations(shape.children, childDrawingFrame(frame, shape.id, shape, shape.childBounds), locations);
  }
  return locations;
}

const findSlide = (ast: Ast, id: string): Slide | undefined => ast.presentation.slides.find(slide => slide.id === id);
const movable = (shape: Model) => !shape.locks?.noMove && !shape.locks?.noResize && !shape.locks?.noRot &&
  !shape.locks?.noChangeAspect && !shape.locks?.noEditPoints;

function connectorsAffectedByMove(locations: ReadonlyMap<string, Location>, movingId: string): Location[] {
  const moves = (target: Location) => target.shape.id === movingId || isInDrawingGroup(target.frame, movingId);
  return [...locations.values()].filter(connector => {
    const { shape, frame } = connector;
    if (shape.type !== 'connector' || !movable(shape)) return false;
    const parentMoves = isInDrawingGroup(frame, movingId);
    return [shape.startConnection, shape.endConnection].some(reference => {
      const target = reference && locations.get(reference.shapeId);
      return target && moves(target) !== parentMoves;
    });
  });
}

export function isPptxConnectorAnchorEdit(ast: Ast, command: Command): boolean {
  if (command.kind === 'presentation.setConnectorConnections') return true;
  if (command.kind !== 'presentation.setShapeTransform') return false;
  const slide = findSlide(ast, command.slideId);
  return !!slide && connectorsAffectedByMove(drawingLocations(slide.elements), command.shapeId).length > 0;
}

function attachment(locations: ReadonlyMap<string, Location>, connector: Location, reference: Connection | undefined | null): DrawingPoint | undefined {
  if (!reference || reference.shapeId === connector.shape.id || !Number.isSafeInteger(reference.index) || reference.index < 0) return;
  const target = locations.get(reference.shapeId);
  const point = target?.shape.geometry?.connections?.[reference.index];
  return target && point && convertDrawingPoint(pointInParent(target.shape, point), target.frame, connector.frame);
}

function fitConnector(connector: Location, locations: ReadonlyMap<string, Location>,
  start?: Connection | null, end?: Connection | null) {
  const shape = connector.shape;
  const first = attachment(locations, connector, start) ?? pointInParent(shape, { x: 0, y: 0 });
  const last = attachment(locations, connector, end) ?? pointInParent(shape, { x: shape.bounds.width, y: shape.bounds.height });
  return {
    bounds: {
      x: Math.round(Math.min(first.x, last.x)), y: Math.round(Math.min(first.y, last.y)),
      width: Math.max(1, Math.round(Math.abs(last.x - first.x))), height: Math.max(1, Math.round(Math.abs(last.y - first.y))),
    },
    rotation: 0, flipHorizontal: first.x > last.x, flipVertical: first.y > last.y,
  };
}

export function editPptxConnectorAnchors(ast: Ast, command: Command) {
  const slide = findSlide(ast, command.slideId);
  if (!slide) throw new Error('PPTX connection object was not found');
  const locations = drawingLocations(slide.elements);
  const target = locations.get(command.shapeId);
  if (!target) throw new Error('PPTX connection object was not found');
  const changes: NonNullable<ReturnType<typeof applyPptxAstCommand>>[] = [];
  let current = ast;
  const apply = (edit: Record<string, unknown>) => {
    const change = applyPptxAstCommand(current, edit);
    if (change?.changed) {
      current = change.ast;
      changes.push(Object.freeze({ ...change, changedParts: Object.freeze([slide.partPath]) }));
    }
  };
  const refit = (connector: Location, scene: ReadonlyMap<string, Location>, start?: Connection | null, end?: Connection | null) => {
    const shape = connector.shape;
    const next = fitConnector(connector, scene, start, end);
    const identical = Object.entries(next.bounds).every(([key, value]) => value === shape.bounds[key as keyof DrawingBounds])
      && (shape.rotation ?? 0) === next.rotation
      && !!shape.flipHorizontal === next.flipHorizontal && !!shape.flipVertical === next.flipVertical;
    if (!identical) apply({ kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: shape.id, ...next });
  };

  if (command.kind === 'presentation.setConnectorConnections') {
    if (target.shape.type !== 'connector') throw new TypeError('Select a connector to attach its endpoints');
    if (!movable(target.shape)) throw new Error('The connector endpoints are locked');
    const { startConnection, endConnection } = command;
    for (const reference of [startConnection, endConnection]) {
      if (reference !== null && !attachment(locations, target, reference)) {
        throw new RangeError('Choose a valid connection site on a shape on the current slide');
      }
    }
    apply(command);
    refit(target, locations, startConnection, endConnection);
  } else {
    apply(command);
    if (changes.length) {
      const moved = drawingLocations(findSlide(current, slide.id)!.elements);
      for (const connector of connectorsAffectedByMove(moved, command.shapeId)) {
        refit(connector, moved, connector.shape.startConnection, connector.shape.endConnection);
      }
    }
  }
  return { ast: current, changes };
}
