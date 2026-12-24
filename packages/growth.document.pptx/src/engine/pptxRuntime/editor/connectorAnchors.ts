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
import { itemAt } from '@mokrew/contracts/field-values';
import { fitDrawingLine } from '@mokrew/document/drawing/drawing-line';
import {
  childDrawingFrame, convertDrawingPoint, isInDrawingGroup, pageFrame, pointInParent,
  type DrawingBounds, type DrawingFrame, type DrawingPoint,
} from './drawingFrame.js';
import { isSealedPptxSnapshot } from '../ast/immutable.js';
import { isPptxShapeArrangement } from '../ast/shapeArrangement.js';
import { applyPptxAstCommand } from './presentationMutations.js';

type Connection = { shapeId: string; index: number };
type Model = import('../presentationTypes.js').PresentationDrawing;
type Command = { slideId?: string; shapeId?: string; kind: string; startConnection?: Connection | null; endConnection?: Connection | null;
  startPoint?: DrawingPoint; endPoint?: DrawingPoint };
type Ast = import('../presentationTypes.js').PresentationSnapshot;
type Slide = { id: string; partPath: string; elements: readonly Model[] };
type Location = { shape: Model; frame: DrawingFrame };

function findDrawing(elements: readonly Model[], id: string): Model | undefined {
  for (const shape of elements) {
    if (shape.id === id) return shape;
    const nested = shape.children && findDrawing(shape.children, id);
    if (nested) return nested;
  }
}

function drawingLocations(elements: readonly Model[], frame = pageFrame, locations = new Map<string, Location>()): Map<string, Location> {
  for (const shape of elements) {
    locations.set(shape.id, { shape, frame });
    if (shape.children) drawingLocations(shape.children, childDrawingFrame(frame, shape.id, shape, shape.childBounds), locations);
  }
  return locations;
}

const findSlide = (ast: Ast, id?: string): Slide | undefined => ast.presentation.slides.find(slide => slide.id === id);
const movable = (shape: Model) => !shape.locks?.noMove && !shape.locks?.noResize && !shape.locks?.noRot &&
  !shape.locks?.noChangeAspect && !shape.locks?.noEditPoints;

// A move only needs connector recalculation when an attached connector
// moves directly, or a reference crosses the boundary of a moving group.
// Track group membership by ID here. The actual edit still resolves full
// coordinate frames. Like drawingLocations, the last occurrence wins.
function movesAttachedEnd(elements: readonly Model[], movingId: string): boolean {
  type Attached = { shape: Model; moving: boolean };
  const membership = new Map<string, boolean | Attached>();
  let attached = false;
  function collect(items: readonly Model[], parentMoves: boolean) {
    for (const shape of items) {
      const moving = parentMoves || shape.id === movingId;
      if (shape.type === 'connector' && (shape.startConnection || shape.endConnection) && movable(shape)) {
        membership.set(shape.id, { shape, moving });
        attached = true;
      } else membership.set(shape.id, moving);
      if (shape.children) collect(shape.children, moving);
    }
  }
  collect(elements, false);
  if (!attached) return false;
  function crossesGroup(reference: Connection | undefined, moving: boolean): boolean {
    if (!reference) return false;
    const target = membership.get(reference.shapeId);
    return target !== undefined && (typeof target === 'boolean' ? target : target.moving) !== moving;
  }
  for (const location of membership.values()) {
    if (typeof location === 'boolean') continue;
    const { shape, moving } = location;
    if (shape.id === movingId || crossesGroup(shape.startConnection, moving) || crossesGroup(shape.endConnection, moving)) return true;
  }
  return false;
}

function connectorsAffectedByMove(locations: ReadonlyMap<string, Location>, movingId: string): Location[] {
  const affected: Location[] = [];
  const crosses = (reference: Connection | undefined, parentMoves: boolean) => {
    const target = reference && locations.get(reference.shapeId);
    return target && (target.shape.id === movingId || isInDrawingGroup(target.frame, movingId)) !== parentMoves;
  };
  for (const connector of locations.values()) {
    const { shape, frame } = connector;
    if (shape.type !== 'connector' || !movable(shape)) continue;
    const parentMoves = isInDrawingGroup(frame, movingId);
    if (crosses(shape.startConnection, parentMoves) || crosses(shape.endConnection, parentMoves)) affected.push(connector);
  }
  return affected;
}

function hasAttachedConnector(elements: readonly Model[]): boolean {
  return elements.some(shape => shape.type === 'connector' && movable(shape) && (shape.startConnection || shape.endConnection)
    || shape.children && hasAttachedConnector(shape.children));
}

// Arrangement transforms apply to top-level objects. Endpoints in the
// same group already inherit its transform. Cross-group endpoints need
// the final coordinate systems of both groups, even if both were moved.
function arrangedRoot(location: Location, changed: ReadonlySet<string>): string | undefined {
  let id = location.shape.id;
  for (let frame: DrawingFrame | undefined = location.frame; frame; frame = frame.parent) {
    if (frame.group) id = frame.group;
  }
  return changed.has(id) ? id : undefined;
}

// Preflight and commit normally address the same drawing on the same
// frozen page. Remember only its topology decision, never its coordinates.
const moveDecision = new WeakMap<readonly Model[], { id: string; attached: boolean }>();

export function isPptxConnectorAnchorEdit(ast: Ast, command: Command): boolean {
  if (command.kind === 'presentation.setConnectorConnections' || command.kind === 'presentation.setShapePreset') return true;
  if (isPptxShapeArrangement(command.kind ?? '')) {
    const slide = findSlide(ast, command.slideId);
    return !!slide && hasAttachedConnector(slide.elements);
  }
  if (command.kind !== 'presentation.setShapeTransform') return false;
  const slide = findSlide(ast, command.slideId);
  if (!slide) return false;
  const elements = slide.elements, id = command.shapeId;
  if (!id) return false;
  if (!isSealedPptxSnapshot(elements) || id.length > 10) return movesAttachedEnd(elements, id);
  const last = moveDecision.get(elements);
  if (last?.id === id) return last.attached;
  const attached = movesAttachedEnd(elements, id);
  moveDecision.set(elements, { id, attached });
  return attached;
}

function connectionSites(shape?: Model) {
  const geometry = shape?.geometry;
  return geometry && 'connections' in geometry ? geometry.connections : undefined;
}

function attachment(locations: ReadonlyMap<string, Location>, connector: Location, reference: Connection | undefined | null): DrawingPoint | undefined {
  if (!reference || reference.shapeId === connector.shape.id || !Number.isSafeInteger(reference.index) || reference.index < 0) return;
  const target = locations.get(reference.shapeId);
  const point = connectionSites(target?.shape)?.[reference.index];
  return target && point && convertDrawingPoint(pointInParent(target.shape, point), target.frame, connector.frame);
}

function fitConnector(connector: Location, locations: ReadonlyMap<string, Location>,
  start?: Connection | null, end?: Connection | null, startPoint?: DrawingPoint, endPoint?: DrawingPoint) {
  const shape = connector.shape;
  const first = attachment(locations, connector, start) ?? startPoint ?? pointInParent(shape, { x: 0, y: 0 });
  const last = attachment(locations, connector, end) ?? endPoint ?? pointInParent(shape, { x: shape.bounds.width, y: shape.bounds.height });
  return fitDrawingLine(first, last, false, 0);
}

export function editPptxConnectorAnchors(ast: Ast, command: Command) {
  const slide = findSlide(ast, command.slideId);
  if (!slide) throw new Error('PPTX connection object was not found');
  const changes: NonNullable<ReturnType<typeof applyPptxAstCommand>>[] = [];
  let current = ast;
  const apply = (edit: Parameters<typeof applyPptxAstCommand>[1]) => {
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

  if (isPptxShapeArrangement(command.kind ?? '')) {
    apply(command);
    if (!changes.length) return { ast: current, changes };
    const elements = findSlide(current, slide.id)?.elements ?? slide.elements;
    const changed = new Set(elements.filter((shape, i) => shape !== slide.elements[i]).map(shape => shape.id));
    const scene = drawingLocations(elements);
    for (const connector of scene.values()) {
      const line = connector.shape;
      if (line.type !== 'connector' || !movable(line) || !(line.startConnection || line.endConnection)) continue;
      const root = arrangedRoot(connector, changed);
      const crosses = (reference?: Connection) => {
        const endpoint = reference && scene.get(reference.shapeId);
        return endpoint && arrangedRoot(endpoint, changed) !== root;
      };
      if (changed.has(line.id) || crosses(line.startConnection) || crosses(line.endConnection)) {
        refit(connector, scene, line.startConnection, line.endConnection);
      }
    }
  } else if (command.kind === 'presentation.setConnectorConnections') {
    const locations = drawingLocations(slide.elements);
    if (!command.shapeId) throw new Error('PPTX connection object was not found');
    const target = locations.get(command.shapeId);
    if (!target) throw new Error('PPTX connection object was not found');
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
    // A transform only uses the coordinates *after* the move. Verify
    // its target without constructing an unused set of original frames.
    if (!command.shapeId) throw new Error('PPTX connection object was not found');
    const target = command.kind === 'presentation.setShapeTransform'
      ? findDrawing(slide.elements, command.shapeId)
      : drawingLocations(slide.elements).get(command.shapeId)?.shape;
    if (!target) throw new Error('PPTX connection object was not found');
    apply(command);
    if (changes.length) {
      const moved = drawingLocations(findSlide(current, slide.id)?.elements ?? slide.elements);
      const own = moved.get(command.shapeId);
      if (own?.shape.type === 'connector' && movable(own.shape) && (own.shape.startConnection || own.shape.endConnection)) {
        refit(own, moved, own.shape.startConnection, own.shape.endConnection);
      }
      if (command.kind === 'presentation.setShapePreset') {
        // Site indices are local to each geometry. Keep the closest physical
        // attachment instead of sending a right-side line to the new top.
        const nearest = (reference?: Connection) => {
          if (!reference || reference.shapeId !== command.shapeId) return reference;
          const old = connectionSites(target)?.[reference.index];
          const sites = connectionSites(own?.shape);
          if (!old || !sites?.length) throw new Error('The selected shape cannot preserve a connector endpoint');
          const distance = (p: DrawingPoint) => Math.hypot(p.x - old.x, p.y - old.y);
          const index = sites.reduce((best, site, i) => distance(site) < distance(itemAt(sites, best)) ? i : best, 0);
          return { shapeId: reference.shapeId, index };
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
