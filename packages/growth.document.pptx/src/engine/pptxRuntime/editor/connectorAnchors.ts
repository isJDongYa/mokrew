import { fitDrawingLine } from '@mokrew/document/drawing/drawing-line';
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
type Command = { slideId: string; shapeId: string; kind: string; startConnection?: Connection | null; endConnection?: Connection | null;
  startPoint?: DrawingPoint; endPoint?: DrawingPoint };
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
  if (command.kind === 'presentation.setConnectorConnections' || command.kind === 'presentation.setShapePreset') return true;
  if (command.kind !== 'presentation.setShapeTransform') return false;
  const slide = findSlide(ast, command.slideId);
  if (!slide) return false;
  const locations = drawingLocations(slide.elements);
  const shape = locations.get(command.shapeId)?.shape;
  return (shape?.type === 'connector' && movable(shape) && !!(shape.startConnection || shape.endConnection))
    || connectorsAffectedByMove(locations, command.shapeId).length > 0;
}

function attachment(locations: ReadonlyMap<string, Location>, connector: Location, reference: Connection | undefined | null): DrawingPoint | undefined {
  if (!reference || reference.shapeId === connector.shape.id || !Number.isSafeInteger(reference.index) || reference.index < 0) return;
  const target = locations.get(reference.shapeId);
  const point = target?.shape.geometry?.connections?.[reference.index];
  return target && point && convertDrawingPoint(pointInParent(target.shape, point), target.frame, connector.frame);
}

function fitConnector(connector: Location, locations: ReadonlyMap<string, Location>,
  start?: Connection | null, end?: Connection | null, startPoint?: DrawingPoint, endPoint?: DrawingPoint) {
  const shape = connector.shape;
  const first = attachment(locations, connector, start) ?? startPoint ?? pointInParent(shape, { x: 0, y: 0 });
  const last = attachment(locations, connector, end) ?? endPoint ?? pointInParent(shape, { x: shape.bounds.width, y: shape.bounds.height });
  return fitDrawingLine(first, last);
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
  const refit = (connector: Location, scene: ReadonlyMap<string, Location>, start?: Connection | null, end?: Connection | null,
    startPoint?: DrawingPoint, endPoint?: DrawingPoint) => {
    const shape = connector.shape;
    const next = fitConnector(connector, scene, start, end, startPoint, endPoint);
    const identical = Object.entries(next.bounds).every(([key, value]) => value === shape.bounds[key as keyof DrawingBounds])
      && (shape.rotation ?? 0) === next.rotation
      && !!shape.flipHorizontal === next.flipHorizontal && !!shape.flipVertical === next.flipVertical;
    if (!identical) apply({ kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: shape.id, ...next });
  };

  if (command.kind === 'presentation.setConnectorConnections') {
    if (target.shape.type !== 'connector') throw new TypeError('Select a connector to attach its endpoints');
    if (!movable(target.shape)) throw new Error('The connector endpoints are locked');
    // An omitted endpoint stays attached. Only an explicit null detaches it.
    if (command.startConnection === undefined && command.endConnection === undefined) {
      throw new TypeError('Choose at least one connector endpoint');
    }
    const { startConnection = target.shape.startConnection ?? null,
      endConnection = target.shape.endConnection ?? null, startPoint, endPoint } = command;
    for (const [reference, before] of [[startConnection, target.shape.startConnection], [endConnection, target.shape.endConnection]] as const) {
      if (reference !== null && !attachment(locations, target, reference)) {
        throw new RangeError('Choose a valid connection site on a shape on the current slide');
      }
      if (reference && (reference.shapeId !== before?.shapeId || reference.index !== before?.index)
        && locations.get(reference.shapeId)?.shape.locks?.noSelect) throw new RangeError('The target shape does not allow attachment');
    }
    const freePoint = (point: DrawingPoint | undefined, connection: Connection | null | undefined) => {
      if (point === undefined) return;
      if (connection !== null || !point || ![point.x, point.y].every(Number.isSafeInteger)) {
        throw new TypeError('A free connector endpoint requires document coordinates and no attachment');
      }
      const projected = convertDrawingPoint(point, pageFrame, target.frame);
      if (!projected || [projected.x, projected.y].some(coordinate => Math.abs(coordinate) > 27_273_042_316_900)) {
        throw new RangeError('The free connector endpoint is outside its drawing frame');
      }
      return projected;
    };
    const first = freePoint(startPoint, startConnection), last = freePoint(endPoint, endConnection);
    apply({ kind: command.kind, slideId: slide.id, shapeId: target.shape.id, startConnection, endConnection });
    refit(target, locations, startConnection, endConnection, first, last);
  } else {
    apply(command);
    if (changes.length) {
      const moved = drawingLocations(findSlide(current, slide.id)!.elements);
      const own = moved.get(command.shapeId);
      if (own?.shape.type === 'connector' && movable(own.shape) && (own.shape.startConnection || own.shape.endConnection)) {
        refit(own, moved, own.shape.startConnection, own.shape.endConnection);
      }
      if (command.kind === 'presentation.setShapePreset') {
        // Site indices are local to each geometry. Keep the closest physical
        // attachment instead of sending a right-side line to the new top.
        const nearest = (reference?: Connection) => {
          if (reference?.shapeId !== command.shapeId) return reference;
          const old = target.shape.geometry?.connections?.[reference.index];
          const sites = own?.shape.geometry?.connections;
          if (!old || !sites?.length) throw new Error('The selected shape cannot preserve a connector endpoint');
          const distance = (p: DrawingPoint) => Math.hypot(p.x - old.x, p.y - old.y);
          const index = sites.reduce((best, site, i) => distance(site) < distance(sites[best]!) ? i : best, 0);
          return { shapeId: command.shapeId, index };
        };
        for (const connector of moved.values()) {
          const line = connector.shape;
          if (line.type !== 'connector' || ![line.startConnection, line.endConnection].some(ref => ref?.shapeId === command.shapeId)) continue;
          if (!movable(line)) throw new Error('The connector endpoints are locked');
          const start = nearest(line.startConnection), end = nearest(line.endConnection);
          apply({ kind: 'presentation.setConnectorConnections', slideId: slide.id, shapeId: line.id,
            startConnection: start ?? null, endConnection: end ?? null });
          refit(connector, moved, start, end);
        }
        return { ast: current, changes };
      }
      for (const connector of connectorsAffectedByMove(moved, command.shapeId)) {
        refit(connector, moved, connector.shape.startConnection, connector.shape.endConnection);
      }
    }
  }
  return { ast: current, changes };
}
