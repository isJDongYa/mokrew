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
import { optionalField, omitUndefined, isList, itemAt } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { relativePptxShapePosition } from '../presentation/shapeOrder.js';

// Keep model reads in the same depth-first order as the native drawing tree.
export function orderPptxModels(elements: readonly PresentationDrawing[], models: readonly import('./model3d.js').PptxModel3d[]) {
  const positions = new Map<string | undefined, number>();
  function visit(items: readonly PresentationDrawing[]) {
    for (const shape of items) {
      positions.set(shape.id, positions.size);
      if (shape.children) visit(shape.children);
    }
  }
  visit(elements);
  return Object.freeze([...models].sort((a, b) => (positions.get(a.drawingId) ?? -1) - (positions.get(b.drawingId) ?? -1)));
}

export function editPptxAstShapeTreeStructure(ast: PresentationSnapshot, command: PresentationEdit) {
  if (command.kind === 'presentation.setConnectorConnections') return setConnectorConnections(ast, command);
  if (command.kind !== 'presentation.reorderShape') return undefined;
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const reordered = reorderShape(slide.elements, command);
  if (!reordered.found || command.shapeId === undefined) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (reordered.previousPosition === reordered.position) return noChange(ast);

  const slideNodeId = `pptx:slide:${slide.id}`;
  const shapeNodeId = `pptx:shape:${slide.id}:${command.shapeId}`;
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({
    ...slide,
    elements: reordered.elements,
    ...(slide.models3d && slide.models3d.length > 1 ? { models3d: orderPptxModels(reordered.elements, slide.models3d) } : {}),
    directElements: reflectDrawingOrder(slide.directElements ?? slide.elements, reordered.elements),
    meta: dirtyNodeMeta(slide.meta),
  });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, slideNodeId, shapeNodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, slideNodeId, ['shapeOrder']),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, Object.freeze({
        kind: command.kind, slideId: slide.id, shapeId: command.shapeId,
        siblingOrder: reordered.siblingOrder,
      })]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([slideNodeId, shapeNodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'move', nodeId: shapeNodeId,
      before: reordered.previousPosition, after: reordered.position,
    })]),
    inverse: Object.freeze({
      kind: command.kind, slideId: slide.id,
      shapeId: command.shapeId, position: reordered.previousPosition,
    }),
  });
}

function setConnectorConnections(ast: PresentationSnapshot, command: PresentationEdit) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const connector = findElement(slide.elements, command.shapeId);
  if (!connector) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (connector.type !== 'connector') {
    throw new TypeError(`PPTX connector endpoint editing requires a connector shape: ${command.shapeId}`);
  }
  if (connector.locks?.noEditPoints === true) {
    throw new Error(`PPTX connector endpoint editing is locked for shape ${command.shapeId} (noEditPoints)`);
  }
  const startConnection = validatedConnection(slide.elements, connector.id, command.startConnection, 'startConnection');
  const endConnection = validatedConnection(slide.elements, connector.id, command.endConnection, 'endConnection');
  if (JSON.stringify(connector.startConnection) === JSON.stringify(startConnection)
    && JSON.stringify(connector.endConnection) === JSON.stringify(endConnection)) return noChange(ast);
  const nodeId = `pptx:shape:${slide.id}:${connector.id}`;
  const elements = updateElement(slide.elements, connector.id, (element) => Object.freeze(omitUndefined({
    ...element,
    startConnection,
    endConnection,
    meta: dirtyNodeMeta(element.meta),
  })));
  const slides = [...ast.presentation.slides];
  slides[slideIndex] = Object.freeze({ ...slide, elements, meta: dirtyNodeMeta(slide.meta) });
  const rootMeta = dirtyNodeMeta(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, ['connections']),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, Object.freeze({
        kind: 'presentation.setConnectorConnections', slideId: slide.id, shapeId: connector.id,
        ...optionalField('startConnection', command.startConnection), ...optionalField('endConnection', command.endConnection),
      })]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'property', nodeId, property: 'connections',
      before: Object.freeze({ startConnection: connector.startConnection, endConnection: connector.endConnection }),
      after: Object.freeze({ startConnection, endConnection }),
    })]),
    inverse: Object.freeze({
      kind: command.kind, slideId: slide.id, shapeId: connector.id,
      startConnection: connector.startConnection ?? null,
      endConnection: connector.endConnection ?? null,
    }),
  });
}

function validatedConnection(elements: readonly PresentationDrawing[], connectorId: string, value: PresentationEdit['startConnection'], field: string) {
  if (value === null) return undefined;
  if (!value || typeof value !== 'object' || isList(value)) {
    throw new TypeError(`PPTX ${field} must be a connection object or null`);
  }
  if (typeof value.shapeId !== 'string' || value.shapeId.length === 0) {
    throw new TypeError(`PPTX ${field}.shapeId must be a non-empty string`);
  }
  if (value.shapeId === connectorId) throw new TypeError(`PPTX ${field} cannot target its own connector shape`);
  if (!findElement(elements, value.shapeId)) throw new Error(`PPTX shape was not found: ${value.shapeId}`);
  if (!Number.isSafeInteger(value.index) || value.index < 0) {
    throw new TypeError(`PPTX ${field}.index must be a nonnegative integer`);
  }
  return Object.freeze({ shapeId: value.shapeId, index: value.index });
}

type ShapeReorder = { found: false } | { found: true; previousPosition: number; position: number; elements: readonly PresentationDrawing[]; siblingOrder?: readonly string[] };

function reorderShape(elements: readonly PresentationDrawing[], command: PresentationEdit): ShapeReorder {
  const current = elements.findIndex(({ id }) => id === command.shapeId);
  if (current >= 0) {
    let { position } = command;
    if (command.relativeToShapeId !== undefined) {
      const anchor = elements.findIndex(({ id }) => id === command.relativeToShapeId);
      position = relativePptxShapePosition(current, anchor, command.placement);
    }
    if (typeof position !== 'number' || !Number.isSafeInteger(position) || position < 0 || position >= elements.length) {
      throw new RangeError(`PPTX shape z-order position must be between 0 and ${elements.length - 1}: ${position}`);
    }
    if (current === position) return { found: true, previousPosition: current, position, elements };
    const output = [...elements];
    const [target] = output.splice(current, 1);
    if (!target) throw new Error('PPTX shape not found: ' + command.shapeId);
    output.splice(position, 0, target);
    return { found: true, previousPosition: current, position, elements: Object.freeze(output),
      siblingOrder: Object.freeze(output.map(({ id }) => id)) };
  }
  for (const [index, element] of elements.entries()) {
    if (!element.children) continue;
    const nested = reorderShape(element.children, command);
    if (!nested.found) continue;
    if (nested.elements === element.children) return { ...nested, elements };
    const output = [...elements];
    output[index] = Object.freeze({ ...element, children: nested.elements, meta: dirtyNodeMeta(element.meta) });
    return { ...nested, elements: Object.freeze(output) };
  }
  return { found: false };
}

function reflectDrawingOrder(direct: readonly PresentationDrawing[], effective: readonly PresentationDrawing[]): readonly PresentationDrawing[] {
  const authored = new Map(direct.map(element => [element.id, element]));
  const ordered = effective.map((element) => {
    const origin = authored.get(element.id) ?? element;
    if (!element.children) return origin;
    const children = reflectDrawingOrder(origin.children ?? [], element.children);
    return children === origin.children ? origin : Object.freeze({ ...origin, children });
  });
  return ordered.length === direct.length && ordered.every((element, index) => element === direct[index])
    ? direct : Object.freeze(ordered);
}

function findElement(elements: readonly PresentationDrawing[], shapeId: string | undefined): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
}

function updateElement(elements: readonly PresentationDrawing[], shapeId: string, update: (element: PresentationDrawing) => PresentationDrawing): readonly PresentationDrawing[] {
  return Object.freeze(elements.map((element) => {
    if (element.id === shapeId) return update(element);
    if (!element.children) return element;
    const children = updateElement(element.children, shapeId, update);
    return children === element.children ? element : Object.freeze({ ...element, children });
  }));
}

function addDirtyFields(current: PresentationSnapshot['dirtyFields'], nodeId: string, fields: string[]) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta: PresentationDrawing['meta']) {
  if (!meta) throw new Error('PPTX shape metadata is missing');
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
