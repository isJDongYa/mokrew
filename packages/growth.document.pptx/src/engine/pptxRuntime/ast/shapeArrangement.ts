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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { pptxAspectRatioMatches } from '../presentation/aspectRatio.js';

const KINDS = new Set([
  'presentation.alignShapes',
  'presentation.distributeShapes',
  'presentation.translateShapes',
  'presentation.scaleShapes',
  'presentation.rotateShapes',
]);

export function isPptxShapeArrangement(kind: string): boolean {
  return KINDS.has(kind);
}

export function arrangePptxAstShapes(ast: PresentationSnapshot, command: PresentationEdit) {
  if (!isPptxShapeArrangement(command.kind)) return undefined;
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const alignToSlide = command.kind === 'presentation.alignShapes' && command.relativeTo === 'slide';
  const minimum = alignToSlide ? 1 : command.kind === 'presentation.distributeShapes' ? 3 : 2;
  const ids = validatedIds(command.shapeIds, minimum);
  const selected = ids.map((id) => {
    const shape = slide.elements.find((candidate) => candidate.id === id);
    if (!shape) throw new Error(`PPTX top-level shape was not found: ${id}`);
    return shape;
  });
  const transforms = calculateTransforms(selected, command, ast.presentation.slideSize);
  const changed = selected.filter((shape) => JSON.stringify(shapeTransform(shape)) !== JSON.stringify(transforms.get(shape.id)));
  if (changed.length === 0) return noChange(ast);
  for (const shape of changed) {
    const transform = transforms.get(shape.id);
    if (!transform) throw new Error('PPTX selection has no transform for shape ' + shape.id);
    assertTransformUnlocked(shape, transform);
  }

  const changedIds = new Set(changed.map(({ id }) => id));
  const elements = Object.freeze(slide.elements.map(shape => changedIds.has(shape.id)
    ? Object.freeze({ ...shape, ...transforms.get(shape.id), transformExplicit: true, ...optionalField('meta', shape.meta && dirtyNodeMeta(shape.meta)) })
    : shape));
  const slides = [...ast.presentation.slides];
  const directElements = slide.directElements && Object.freeze(slide.directElements.map((shape) =>
    changedIds.has(shape.id) ? Object.freeze({ ...shape, ...transforms.get(shape.id), transformExplicit: true,
      ...(shape.meta && { meta: shape.meta && dirtyNodeMeta(shape.meta) }) }) : shape));
  slides[slideIndex] = Object.freeze({ ...slide, elements, directElements, meta: dirtyNodeMeta(slide.meta) });
  const rootMeta = dirtyNodeMeta(ast.meta);
  const dirtyNodeIds = new Set(ast.dirtyNodeIds);
  let dirtyFields = ast.dirtyFields;
  for (const shape of changed) {
    const nodeId = `pptx:shape:${slide.id}:${shape.id}`;
    dirtyNodeIds.add(nodeId);
    dirtyFields = addDirtyFields(dirtyFields, nodeId, ['transform']);
  }
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...dirtyNodeIds]),
      dirtyFields,
    }),
    changed: true,
    changedNodeIds: Object.freeze(changed.map(({ id }) => `pptx:shape:${slide.id}:${id}`)),
    structuralChanges: Object.freeze(changed.map((shape) => Object.freeze({
      kind: 'property', nodeId: `pptx:shape:${slide.id}:${shape.id}`, property: 'transform',
      before: shapeTransform(shape), after: transforms.get(shape.id),
    }))),
    inverse: Object.freeze({
      kind: 'document.batch',
      commands: Object.freeze(changed.map((shape) => Object.freeze({
        kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: shape.id,
        ...shapeTransform(shape),
      }))),
    }),
  });
}

function calculateTransforms(shapes: readonly PresentationDrawing[], command: PresentationEdit, slideSize: {width: number; height: number}) {
  const output = new Map(shapes.map((shape) => [shape.id, shapeTransform(shape)]));
  if (command.kind === 'presentation.translateShapes') {
    const deltaX = safeInteger(command.deltaX, 'translation deltaX');
    const deltaY = safeInteger(command.deltaY, 'translation deltaY');
    if (deltaX === 0 && deltaY === 0) throw new RangeError('PPTX shape translation must move at least one axis');
    for (const shape of shapes) output.set(shape.id, transform(shape, {
      x: safeInteger(shape.bounds.x + deltaX, 'translated x'),
      y: safeInteger(shape.bounds.y + deltaY, 'translated y'),
    }));
    return output;
  }
  if (command.kind === 'presentation.scaleShapes') return scaleTransforms(shapes, command.bounds);
  if (command.kind === 'presentation.rotateShapes') return rotateTransforms(shapes, command.deltaDegrees);
  if (command.kind === 'presentation.alignShapes') {
    if (command.relativeTo !== undefined && !['slide', 'selection'].includes(command.relativeTo)) {
      throw new TypeError('PPTX shape alignment reference must be the slide or current selection');
    }
    return alignTransforms(shapes, command.alignment, command.relativeTo === 'slide' ? { x: 0, y: 0, ...slideSize } : undefined);
  }
  return distributeTransforms(shapes, command.direction);
}

function alignTransforms(shapes: readonly PresentationDrawing[], alignment: string | undefined, reference: PresentationEdit['bounds']) {
  if (!alignment || !['left', 'center', 'right', 'top', 'middle', 'bottom'].includes(alignment)) {
    throw new TypeError(`PPTX shape alignment is unsupported: ${alignment}`);
  }
  const visuals = new Map(shapes.map(shape => [shape.id, projectedBounds(shape)]));
  const bounds = reference ?? unionBounds([...visuals.values()]);
  return new Map(shapes.map((shape) => {
    const visual = visuals.get(shape.id) ?? projectedBounds(shape);
    let { x, y } = visual;
    if (alignment === 'left') x = bounds.x;
    if (alignment === 'center') x = bounds.x + (bounds.width - visual.width) / 2;
    if (alignment === 'right') x = bounds.x + bounds.width - visual.width;
    if (alignment === 'top') y = bounds.y;
    if (alignment === 'middle') y = bounds.y + (bounds.height - visual.height) / 2;
    if (alignment === 'bottom') y = bounds.y + bounds.height - visual.height;
    return [shape.id, transform(shape, { x: Math.round(shape.bounds.x + x - visual.x), y: Math.round(shape.bounds.y + y - visual.y) })];
  }));
}

function distributeTransforms(shapes: readonly PresentationDrawing[], direction: string | undefined) {
  if (!direction || !['horizontal', 'vertical'].includes(direction)) {
    throw new TypeError(`PPTX shape distribution direction is unsupported: ${direction}`);
  }
  const horizontal = direction === 'horizontal';
  const visuals = new Map(shapes.map(shape => [shape.id, projectedBounds(shape)]));
  const startValue = (shape: PresentationDrawing) => (visuals.get(shape.id) ?? projectedBounds(shape))[horizontal ? 'x' : 'y'];
  const sizeValue = (shape: PresentationDrawing) => (visuals.get(shape.id) ?? projectedBounds(shape))[horizontal ? 'width' : 'height'];
  const ordered = [...shapes].sort((left, right) => startValue(left) - startValue(right));
  const first = ordered[0], last = ordered.at(-1);
  if (!first || !last) throw new Error('No PPTX shapes to distribute');
  const start = startValue(first);
  const end = startValue(last) + sizeValue(last);
  const gap = (end - start - ordered.reduce((sum, shape) => sum + sizeValue(shape), 0)) / (ordered.length - 1);
  let cursor = start;
  const output = new Map(shapes.map((shape) => [shape.id, shapeTransform(shape)]));
  for (const [index, shape] of ordered.entries()) {
    const coordinate = index === ordered.length - 1 ? end - sizeValue(shape) : cursor;
    const axis = horizontal ? 'x' : 'y';
    output.set(shape.id, transform(shape, { [axis]: Math.round(shape.bounds[axis] + coordinate - startValue(shape)) }));
    cursor += sizeValue(shape) + gap;
  }
  return output;
}

function scaleTransforms(shapes: readonly PresentationDrawing[], target: PresentationEdit['bounds']) {
  const source = selectionBounds(shapes);
  const bounds = validatedBounds(target);
  if (JSON.stringify(source) === JSON.stringify(bounds)) throw new RangeError('PPTX shape scale must change the selection bounds');
  return new Map(shapes.map((shape) => {
    const left = scaleCoordinate(shape.bounds.x, source.x, source.width, bounds.x, bounds.width);
    const top = scaleCoordinate(shape.bounds.y, source.y, source.height, bounds.y, bounds.height);
    const right = scaleCoordinate(shape.bounds.x + shape.bounds.width, source.x, source.width, bounds.x, bounds.width);
    const bottom = scaleCoordinate(shape.bounds.y + shape.bounds.height, source.y, source.height, bounds.y, bounds.height);
    return [shape.id, transform(shape, {
      x: left, y: top, width: Math.max(1, right - left), height: Math.max(1, bottom - top),
    })];
  }));
}

function rotateTransforms(shapes: readonly PresentationDrawing[], value: PresentationEdit['deltaDegrees']) {
  const delta = Number(value);
  if (!Number.isFinite(delta)) throw new TypeError('PPTX shape rotation deltaDegrees must be finite');
  if (delta === 0 || delta % 360 === 0) throw new RangeError('PPTX shape rotation must change the selection');
  const source = selectionBounds(shapes);
  const centerX = source.x + source.width / 2;
  const centerY = source.y + source.height / 2;
  const radians = delta * Math.PI / 180;
  return new Map(shapes.map((shape) => {
    const shapeCenterX = shape.bounds.x + shape.bounds.width / 2;
    const shapeCenterY = shape.bounds.y + shape.bounds.height / 2;
    const x = centerX + (shapeCenterX - centerX) * Math.cos(radians) - (shapeCenterY - centerY) * Math.sin(radians);
    const y = centerY + (shapeCenterX - centerX) * Math.sin(radians) + (shapeCenterY - centerY) * Math.cos(radians);
    return [shape.id, transform(shape, {
      x: safeInteger(Math.round(x - shape.bounds.width / 2), 'rotated x'),
      y: safeInteger(Math.round(y - shape.bounds.height / 2), 'rotated y'),
      rotation: normalizedDegrees((shape.rotation ?? 0) + delta),
    })];
  }));
}

function selectionBounds(shapes: readonly PresentationDrawing[]) {
  return unionBounds(shapes.map(shape => shape.bounds));
}

function unionBounds(bounds: readonly PresentationDrawing['bounds'][]) {
  const x = Math.min(...bounds.map(shape => shape.x));
  const y = Math.min(...bounds.map(shape => shape.y));
  const right = Math.max(...bounds.map(shape => shape.x + shape.width));
  const bottom = Math.max(...bounds.map(shape => shape.y + shape.height));
  return { x, y, width: right - x, height: bottom - y };
}

function projectedBounds(shape: PresentationDrawing) {
  const { x, y, width, height } = shape.bounds;
  if (!shape.rotation) return shape.bounds;
  const radians = shape.rotation / 180 * Math.PI;
  const cosine = Math.abs(Math.cos(radians));
  const sine = Math.abs(Math.sin(radians));
  const projectedWidth = width * cosine + height * sine;
  const projectedHeight = width * sine + height * cosine;
  return { x: x + (width - projectedWidth) / 2, y: y + (height - projectedHeight) / 2, width: projectedWidth, height: projectedHeight };
}

function transform(shape: PresentationDrawing, patch: Partial<PresentationDrawing['bounds']> & {rotation?:number}) {
  const bounds = Object.freeze({ ...shape.bounds, ...patch });
  return Object.freeze({
    bounds: Object.freeze({ x: bounds.x, y: bounds.y, width: bounds.width, height: bounds.height }),
    ...optionalField('rotation', patch.rotation ?? shape.rotation),
    ...optionalField('flipHorizontal', shape.flipHorizontal),
    ...optionalField('flipVertical', shape.flipVertical),
  });
}

function shapeTransform(shape: PresentationDrawing) {
  return Object.freeze({
    bounds: shape.bounds,
    ...optionalField('rotation', shape.rotation),
    ...optionalField('flipHorizontal', shape.flipHorizontal),
    ...optionalField('flipVertical', shape.flipVertical),
  });
}

function assertTransformUnlocked(shape: PresentationDrawing, next: ReturnType<typeof shapeTransform>) {
  const previous = shapeTransform(shape);
  const moved = next.bounds.x !== previous.bounds.x || next.bounds.y !== previous.bounds.y;
  const resized = next.bounds.width !== previous.bounds.width || next.bounds.height !== previous.bounds.height;
  if (moved && shape.locks?.noMove === true) {
    throw new Error(`PPTX move is locked for shape ${shape.id} (noMove)`);
  }
  if (resized && shape.locks?.noResize === true) {
    throw new Error(`PPTX resize is locked for shape ${shape.id} (noResize)`);
  }
  if (resized && shape.locks?.noChangeAspect === true
    && !pptxAspectRatioMatches(previous.bounds, next.bounds)) {
    throw new Error(`PPTX aspect-ratio change is locked for shape ${shape.id} (noChangeAspect)`);
  }
  if (next.rotation !== previous.rotation && shape.locks?.noRot === true) {
    throw new Error(`PPTX rotation is locked for shape ${shape.id} (noRot)`);
  }
}

function validatedIds(value: readonly string[] | undefined, minimum: number): readonly string[] {
  if (!isList(value) || value.length < minimum || new Set(value).size !== value.length
    || value.some((id) => typeof id !== 'string' || id.length === 0)) {
    throw new TypeError(`PPTX shapeIds must contain at least ${minimum} unique identities`);
  }
  return value;
}

function validatedBounds(value: PresentationEdit['bounds']) {
  if (!value || typeof value !== 'object' || isList(value)) throw new TypeError('PPTX selection bounds must be an object');
  const bounds = {
    x: safeInteger(value.x, 'selection x'), y: safeInteger(value.y, 'selection y'),
    width: safeInteger(value.width, 'selection width'), height: safeInteger(value.height, 'selection height'),
  };
  if (bounds.width <= 0 || bounds.height <= 0) throw new TypeError('PPTX selection width and height must be positive');
  return bounds;
}

function scaleCoordinate(value: number, sourceStart: number, sourceSize: number, targetStart: number, targetSize: number) {
  return safeInteger(targetStart + Math.round((value - sourceStart) * targetSize / sourceSize), 'scaled coordinate');
}

function normalizedDegrees(value: number) {
  const normalized = ((value % 360) + 360) % 360;
  return Math.round(normalized * 10) / 10;
}

function safeInteger(value: number | undefined, label: string) {
  const number = Number(value);
  if (!Number.isSafeInteger(number)) throw new TypeError(`PPTX shape ${label} must be a safe integer`);
  return number;
}

function addDirtyFields(current: PresentationSnapshot['dirtyFields'], nodeId: string, fields: string[]) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta>) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
