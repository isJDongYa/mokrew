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
import { isList } from '@mokrew/contracts/field-values';
import { drawingShapeHandleAxes, editDrawingCustomPath, resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry-core';
import type { DrawingGeometrySource, DrawingPathEdit, Guide } from '@mokrew/document/drawing/shape-geometry-core';

import { pptxInsertableShapePresets, pptxInsertableConnectorPresets } from '@mokrew/pptx-shared/pptx-drawing-presets';

type Shape = {
  type?: string;
  bounds: { width: number; height: number };
  geometry?: DrawingGeometrySource;
  locks?: Readonly<Record<string, boolean | undefined>>;
};
type Adjustment = { kind: 'presentation.setShapeAdjustment'; handle: number; values: Record<string, number> };
type PathPoint = { kind: 'presentation.setShapePathPoint'; path: number; step: number; point: number; x?: number; y?: number };
type PathEdit = { kind: 'presentation.editShapePath' } & DrawingPathEdit;
type Change = Adjustment | PathPoint | PathEdit | { kind: 'presentation.setShapePreset'; preset: string };

const editableSteps = new Set(['moveTo', 'lnTo', 'quadBezTo', 'cubicBezTo']);

export function isPptxShapeGeometryEdit(kind: string): boolean {
  return kind === 'presentation.setShapePreset' || kind === 'presentation.setShapeAdjustment' || kind === 'presentation.setShapePathPoint' || kind === 'presentation.editShapePath';
}

/** Change the authored geometry definitions and resolve the same data for the canvas. */
export function editPptxShapeGeometry(shape: Shape, command: Change) {
  if (command.kind === 'presentation.setShapePreset') {
    if (shape.locks?.noChangeShapeType) throw new Error('PPTX shape type is locked (noChangeShapeType)');
    if (shape.type === 'image' && shape.locks?.noCrop) throw new Error('Picture cropping is locked (noCrop)');
    if ((shape.type !== 'shape' && shape.type !== 'image') || !shape.geometry || !shape.bounds.width || !shape.bounds.height) {
      throw new TypeError('A native shape with a two-dimensional drawing frame is required');
    }
    const { preset } = command;
    if (!pptxInsertableShapePresets.includes(preset) || pptxInsertableConnectorPresets.includes(preset)) {
      throw new RangeError('Invalid PPTX shape preset');
    }
    if (shape.geometry.kind === 'preset' && shape.geometry.preset === preset) return;
    const geometry = resolveDrawingShapeGeometry({ kind: 'preset', preset, adjustments: [] }, shape.bounds.width, shape.bounds.height);
    if (!('paths' in geometry) || !geometry.paths.length) throw new RangeError('Missing PPTX shape outline');
    return { field: 'geometryPreset', geometry };
  }
  if (shape.geometry && 'unavailable' in shape.geometry)
    throw new Error('PPTX path unavailable: cyclic geometry guide');
  const adjustment = command.kind === 'presentation.setShapeAdjustment';
  const lock = adjustment ? 'noAdjustHandles' : 'noEditPoints';
  if (shape.locks?.[lock]) throw new Error('PPTX shape geometry is locked (' + lock + ')');

  if (!shape.geometry) {
    if (adjustment) throw new TypeError('Invalid shape adjustment');
    throw new Error('PPTX freeform path point was not found');
  }
  const { width, height } = shape.bounds;
  const authored = command.kind === 'presentation.setShapeAdjustment' ? adjustedGeometry(shape.geometry, width, height, command)
    : command.kind === 'presentation.setShapePathPoint' ? movedGeometryPoint(shape.geometry, command)
      : editDrawingCustomPath(shape.geometry, width, height, command);
  if (!authored) return;
  return {
    field: adjustment ? 'geometryAdjustments' : 'geometryPathPoints',
    geometry: resolveDrawingShapeGeometry(authored, width, height),
  };
}

function adjustedGeometry(geometry: DrawingGeometrySource, width: number, height: number, command: Adjustment) {
  const { handle, values } = command;
  if (!Number.isSafeInteger(handle) || handle < 0 || !values || typeof values !== 'object' || isList(values)) {
    throw new TypeError('Invalid shape adjustment');
  }
  const axes = drawingShapeHandleAxes(geometry, width, height, handle);
  const proposed = Object.entries(values);
  for (const [name, value] of proposed) {
    if (!axes.some(axis => axis.name === name) || !Number.isSafeInteger(value)) {
      throw new TypeError('Invalid native shape adjustment: ' + name);
    }
  }
  const guides = proposed.map(([name, value]) => Object.freeze({ name, formula: 'val ' + value }));
  const constrained = drawingShapeHandleAxes(withAdjustments(geometry, guides), width, height, handle);
  for (const [name, value] of proposed) {
    const axis = constrained.find(item => item.name === name);
    if (!axis || value < axis.min || value > axis.max) {
      throw new RangeError('Value is outside the native shape adjustment range: ' + name);
    }
  }
  const updates = guides.filter(({ name }) => values[name] !== axes.find(axis => axis.name === name)?.current);
  return updates.length ? withAdjustments(geometry, updates) : undefined;
}

function withAdjustments(geometry: DrawingGeometrySource, updates: readonly Guide[]): DrawingGeometrySource {
  const adjustments = [...geometry.adjustments];
  for (const guide of updates) {
    const index = adjustments.findIndex(({ name }) => name === guide.name);
    if (index < 0) adjustments.push(guide);
    else adjustments[index] = guide;
  }
  Object.freeze(adjustments);
  const source = geometry.source && Object.freeze({ ...geometry.source, adjustments });
  return { ...geometry, adjustments, ...(source ? { source } : {}) };
}

function movedGeometryPoint(geometry: DrawingGeometrySource, command: PathPoint): DrawingGeometrySource | undefined {
  const { path: pathIndex, step, point: pointIndex } = command;
  if (![pathIndex, step, pointIndex].every(index => Number.isSafeInteger(index) && index >= 0)) {
    throw new TypeError('Invalid native DrawingML path point');
  }
  const source = geometry.source;
  const path = source?.paths[pathIndex];
  const sequence = path?.commands[step];
  const point = sequence?.points[pointIndex];
  if (geometry.kind !== 'custom' || !source || !path || !sequence || !point || !editableSteps.has(sequence.kind)) {
    throw new Error('PPTX freeform path point was not found');
  }
  const coordinate = (next: number | undefined, previous: string) => {
    if (next === undefined) return previous;
    if (!Number.isSafeInteger(next) || Math.abs(next) > 27273042316900) throw new RangeError('PPTX path point is out of range');
    return String(next);
  };
  const next = { x: coordinate(command.x, point.x), y: coordinate(command.y, point.y) };
  if (next.x === point.x && next.y === point.y) return;
  const points = [...sequence.points];
  points[pointIndex] = Object.freeze(next);
  const commands = [...path.commands];
  commands[step] = Object.freeze({ ...sequence, points });
  const paths = [...source.paths];
  paths[pathIndex] = Object.freeze({ ...path, commands });
  Object.freeze(points);
  Object.freeze(commands);
  Object.freeze(paths);
  return { ...geometry, source: Object.freeze({ ...source, paths }) };
}
