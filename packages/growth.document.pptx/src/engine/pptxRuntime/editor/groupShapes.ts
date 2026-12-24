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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { resolveDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { allocatePptxSlideShapeId } from '../ast/nodeIdentity.js';
import { pptxGroupCompensationReason } from '../ast/groupCompensation.js';
import { childDrawingFrame, convertDrawingPoint, pageFrame, pointInParent } from './drawingFrame.js';
import { removePptxShapeTiming } from './removeShapeTiming.js';

export const pptxGroupCommands = new Set(['presentation.groupShapes', 'presentation.ungroupShape']);

export function editPptxShapeGroups(ast: PresentationSnapshot, command: PresentationEdit) {
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const planned = command.kind === 'presentation.groupShapes' ? groupDrawings(ast, slide, command)
    : ungroupDrawings(ast, slide, command);
  const { id, children, parentId, position, remap, edit, wrappers } = planned;
  const grouping = edit.kind === 'groupDrawing';
  const nodeKey = (shapeId: string) => 'pptx:shape:' + slide.id + ':' + shapeId;
  const slideKey = 'pptx:slide:' + slide.id;
  const groupKey = nodeKey(id);
  const parentKey = parentId ? nodeKey(parentId) : slideKey;
  const rootMeta = modified(ast.meta);
  const nextSlide = Object.freeze({
    ...slide,
    elements: updateSiblings(slide.elements, parentId, remap),
    directElements: slide.directElements && updateSiblings(slide.directElements, parentId, remap, false),
    meta: modified(slide.meta),
  });
  const dirtyFields = { ...ast.dirtyFields };
  dirtyFields[slideKey] = Object.freeze([...new Set([...(dirtyFields[slideKey] ?? []), 'shapeTree'])]);
  if (!grouping) delete dirtyFields[groupKey];
  const added = [...wrappers.values()];
  const destination = (id: string) => {
    const wrapper = wrappers.get(id);
    return grouping ? groupKey : wrapper ? nodeKey(wrapper.id) : parentKey;
  };
  const changedNodeIds = Object.freeze([...new Set([slideKey, parentKey, groupKey,
    ...children.map((item) => nodeKey(item.id)), ...added.map(item => nodeKey(item.id))])]);
  const dirtyNodeIds = Object.freeze([...new Set([...ast.dirtyNodeIds.filter((key: string) => grouping || key !== groupKey), slideKey])]);
  const structuralChanges = [
    { kind: grouping ? 'insert' : 'delete', nodeId: groupKey, parentNodeId: parentKey, position },
    ...added.map(wrapper => ({ kind: 'insert', nodeId: nodeKey(wrapper.id), parentNodeId: parentKey,
      position: position + children.findIndex((child) => wrappers.get(child.id) === wrapper) })),
    ...children.map((child) => ({
      kind: 'move', nodeId: nodeKey(child.id), parentNodeId: destination(child.id),
      before: Object.freeze({ parentNodeId: grouping ? parentKey : groupKey }),
      after: Object.freeze({ parentNodeId: destination(child.id) }),
    })),
  ];
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta,
        slides: Object.freeze(ast.presentation.slides.map((item: PresentationSlide) => item === slide ? nextSlide : item)) }),
      authoredGroupShapeIdsBySlide: drawingGroupIdentities(ast, slide, planned, grouping),
      dirtyFields: Object.freeze(dirtyFields), dirtyNodeIds,
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, Object.freeze(edit)]),
    }),
    changed: true,
    changedNodeIds,
    changedParts: Object.freeze([slide.partPath]),
    structuralChanges: Object.freeze(structuralChanges.map(change => Object.freeze(change))),
    inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
  });
}

function groupDrawings(ast: PresentationSnapshot, slide: PresentationSlide, command: PresentationEdit) {
  const requested = command.shapeIds;
  if (!isList(requested) || requested.length < 2) throw new TypeError('PPTX grouping requires at least two shape identities');
  const ids = new Set(requested.map((value: string) => drawingId(value)));
  if (ids.size !== requested.length) throw new TypeError('PPTX grouping shape identities must be unique');
  const first = locate(slide.elements, ids.values().next().value);
  const chosen = first?.siblings.filter((shape) => ids.has(shape.id));
  if (!first || !chosen || chosen.length !== ids.size) throw new Error('PPTX grouping requires objects from the same drawing parent');
  for (const shape of chosen) {
    if (shape.locks?.noGrp) throw new Error('PPTX grouping is locked for shape ' + shape.id + ' (noGrp)');
    if (shape.type === 'ink' || !shape.bounds || !validBounds(shape.bounds)) {
      throw new Error('PPTX shape requires an explicit transform for grouping: ' + shape.id);
    }
  }
  const id = allocatePptxSlideShapeId(ast, slide);
  const name = command.name ?? ('Group ' + id);
  if (typeof name !== 'string' || !name.trim()) throw new TypeError('PPTX group name must not be empty');
  const bounds = drawingEnvelope(chosen);
  if (!validBounds(bounds)) throw new RangeError('PPTX drawing group bounds are outside the native coordinate range');
  const transform = { bounds, childBounds: bounds, rotation: 0, flipHorizontal: false, flipVertical: false, transformExplicit: true };
  const inheritedTransforms = new Map(chosen.filter((shape) => !shape.transformExplicit).map((shape: PresentationDrawing) => [shape.id, shapeTransform(shape)]));
  const last = chosen.at(-1);
  if (!last) throw new Error('No PPTX objects selected');
  const top = last.id;
  const groupBase = { type: 'group', id, name, ...transform };
  const remap = (siblings: readonly PresentationDrawing[], withMeta: boolean) => {
    const children = Object.freeze(siblings.filter(shape => ids.has(shape.id))
      .map(child => inheritedTransforms.has(child.id) ? updateTransform(child, inheritedTransforms.get(child.id), withMeta) : child));
    const group = Object.freeze({ ...groupBase, children,
      ...(withMeta ? { meta: createNodeMeta({ nodeId: 'pptx:shape:' + slide.id + ':' + id, dirtyState: 'created' }) } : {}) });
    return Object.freeze(siblings.flatMap(node => node.id === top ? [group] : ids.has(node.id) ? [] : [node]));
  };
  const edit = {
    kind: 'groupDrawing' as const, slideId: slide.id, ...optionalField('parentId', first.parentId), shapeId: id, name, bounds,
    memberIds: Object.freeze(chosen.map((shape) => shape.id)),
    transforms: Object.freeze([...inheritedTransforms].map(([shapeId, target]) => Object.freeze({ shapeId, ...target }))),
  };
  return {
    id, children: chosen, parentId: first.parentId,
    position: first.siblings.indexOf(last) - chosen.length + 1, remap, edit, wrappers: new Map<string, PresentationDrawing>(),
  };
}

function ungroupDrawings(ast: PresentationSnapshot, slide: PresentationSlide, command: PresentationEdit) {
  const id = drawingId(command.shapeId);
  const source = locate(slide.elements, id);
  if (!source || source.shape.type !== 'group') throw new Error('PPTX object is not a group: ' + id);
  const group = source.shape;
  if (group.locks?.noUngrp) throw new Error('PPTX ungrouping is locked for shape ' + id + ' (noUngrp)');
  if (group.fill || group.line || group.effects?.length || group.appearance3d || group.clickAction || group.hoverAction) {
    throw new Error('PPTX group cannot be ungrouped while it has collective styling or actions');
  }
  if (!group.children?.length) throw new Error('PPTX group does not contain any ungroupable drawing objects');
  if (drawings(slide.elements).some(item => item.startConnection?.shapeId === id || item.endConnection?.shapeId === id)) {
    throw new Error('PPTX group cannot be ungrouped while connectors target the group');
  }
  if (removePptxShapeTiming(slide, new Set([id]))) {
    throw new Error('PPTX group cannot be ungrouped while animation or timing targets the group');
  }
  const active = new Set(drawings([group]).map(shape => shape.id));
  if ((ast.authoredGroupShapeIdsBySlide?.[slide.id]?.[id] ?? []).some((shapeId: string) => !active.has(shapeId))) {
    throw new Error('PPTX group contains alternate drawings whose positions cannot be preserved during ungrouping');
  }
  const { bounds, childBounds } = group;
  if (!bounds.width || !bounds.height || !childBounds?.width || !childBounds.height) {
    throw new Error('PPTX group transform contains invalid coordinate extents');
  }
  const frame = childDrawingFrame(pageFrame, id, group, childBounds);
  const transforms = new Map<string, ReturnType<typeof shapeTransform>>();
  const wrappers = new Map<string, PresentationDrawing & import('../presentationTypes.js').GroupFrame>();
  const reserved = [...(ast.authoredShapeIdsBySlide?.[slide.id] ?? [])];
  const reasons = new Map(group.children.map((child) => [child.id, pptxGroupCompensationReason(group, child)]));
  const preserveFrame = group.children.length === 1 || [...reasons.values()].includes('shear');
  for (const child of group.children) {
    if (!child.transformExplicit || !child.bounds || !validBounds(child.bounds)) {
      throw new Error('PPTX group member requires an explicit transform for ungrouping: ' + child.id);
    }
    if (!preserveFrame || !reasons.get(child.id)) {
      transforms.set(child.id, ungroupedTransform(group, child, frame));
      continue;
    }
    if (group.children.length === 1) {
      throw new Error('PPTX this drawing needs its current group frame to preserve its appearance');
    }
    const wrapperId = allocatePptxSlideShapeId({ ...ast,
      authoredShapeIdsBySlide: { [slide.id]: reserved } }, slide);
    reserved.push(wrapperId);
    wrappers.set(child.id, Object.freeze({
      type: 'group', id: wrapperId, name: child.name || 'Group ' + wrapperId,
      ...shapeTransform(group), childBounds, transformExplicit: true,
    }));
  }
  const remap = (siblings: readonly PresentationDrawing[], withMeta: boolean) => Object.freeze(siblings.flatMap(shape => shape.id !== id ? [shape]
    : (shape.children ?? []).map((child: PresentationDrawing) => {
      const wrapper = wrappers.get(child.id);
      if (!wrapper) return updateTransform(child, transforms.get(child.id), withMeta);
      return Object.freeze({ ...wrapper, children: Object.freeze([child]),
        ...(withMeta ? { meta: createNodeMeta({ nodeId: 'pptx:shape:' + slide.id + ':' + wrapper.id, dirtyState: 'created' }) } : {}) });
    })));
  const edit = {
    kind: 'ungroupDrawing' as const, slideId: slide.id, ...optionalField('parentId', source.parentId), shapeId: id,
    transforms: Object.freeze([...transforms].map(([shapeId, target]) => Object.freeze({ shapeId, ...target }))),
    wrappers: Object.freeze([...wrappers].map(([memberId, wrapper]) => Object.freeze({ memberId, ...wrapper }))),
  };
  return { id, children: group.children, parentId: source.parentId, position: source.index, remap, edit, wrappers };
}

function ungroupedTransform(group: PresentationDrawing, child: PresentationDrawing, frame: ReturnType<typeof childDrawingFrame>) {
  const { bounds } = child;
  const project = (x: number, y: number) => convertDrawingPoint(pointInParent(child, { x, y }), frame, pageFrame);
  const center = project(bounds.width / 2, bounds.height / 2);
  if (!center || !frame.toPage) throw new Error('PPTX group transform contains invalid coordinate extents');
  const [gx, gy, hx, hy] = frame.toPage;
  const radians = (child.rotation ?? 0) * Math.PI / 180;
  const cos = Math.cos(radians), sin = Math.sin(radians);
  const xSign = child.flipHorizontal ? -1 : 1, ySign = child.flipVertical ? -1 : 1;
  const a = xSign * (gx * cos + hx * sin), b = xSign * (gy * cos + hy * sin);
  const c = ySign * (-gx * sin + hx * cos), d = ySign * (-gy * sin + hy * cos);
  const scaleX = Math.hypot(a, b), scaleY = Math.hypot(c, d);
  if (!scaleX || !scaleY || Math.abs(a * c + b * d) / (scaleX * scaleY) > 1e-7) {
    throw new Error('PPTX ungrouping would skew shape ' + child.id + '. Keep the group to preserve its position and geometry.');
  }
  const width = Math.round(bounds.width * scaleX), height = Math.round(bounds.height * scaleY);
  const flipHorizontal = Boolean(group.flipHorizontal) !== Boolean(child.flipHorizontal);
  const flipVertical = Boolean(group.flipVertical) !== Boolean(child.flipVertical);
  const angle = Math.atan2(flipHorizontal ? -b : b, flipHorizontal ? -a : a) * 180 / Math.PI;
  const rotation = Math.round(angle * 60_000) / 60_000 || 0;
  const next = Object.freeze({ x: Math.round(center.x - width / 2), y: Math.round(center.y - height / 2), width, height });
  if (!validBounds(next)) throw new RangeError('PPTX ungrouping produced an out-of-range transform: ' + child.id);
  return { bounds: next, rotation, flipHorizontal, flipVertical };
}

function shapeTransform(shape: PresentationDrawing) {
  return { bounds: shape.bounds, rotation: shape.rotation ?? 0,
    flipHorizontal: Boolean(shape.flipHorizontal), flipVertical: Boolean(shape.flipVertical) };
}

function updateTransform(shape: PresentationDrawing, transform: ReturnType<typeof shapeTransform> | undefined, withMeta: boolean) {
  if (!transform) throw new Error('Missing group transform for PPTX shape ' + shape.id);
  const { bounds } = transform;
  const geometry = shape.geometry && resolveDrawingShapeGeometry(shape.geometry, bounds.width, bounds.height);
  return Object.freeze({ ...shape, ...transform, transformExplicit: true, ...(geometry ? { geometry } : {}),
    ...(withMeta && shape.meta ? { meta: modified(shape.meta) } : {}) });
}

function drawingEnvelope(items: readonly PresentationDrawing[]) {
  const points = items.flatMap(shape => {
    const { width, height } = shape.bounds;
    return ([[0, 0], [width, 0], [0, height], [width, height]] as const).map(([x, y]) => pointInParent(shape, { x, y }));
  });
  const x = Math.floor(Math.min(...points.map(point => point.x))), y = Math.floor(Math.min(...points.map(point => point.y)));
  return Object.freeze({ x, y, width: Math.max(1, Math.ceil(Math.max(...points.map(point => point.x))) - x),
    height: Math.max(1, Math.ceil(Math.max(...points.map(point => point.y))) - y) });
}

function validBounds({ x, y, width, height }: PresentationDrawing['bounds']) {
  const min = -27273042329600, max = 27273042316900;
  return [x, y, width, height].every(value => Number.isSafeInteger(value) && value >= min && value <= max)
    && width >= 0 && height >= 0;
}

function drawingId(value: string | undefined) {
  if (typeof value !== 'string' || !value.trim()) throw new TypeError('PPTX shapeId must not be empty');
  return value.trim();
}

function locate(items: readonly PresentationDrawing[], id: string | undefined, parentId?: string): {
  shape: PresentationDrawing; parentId?:string; siblings:readonly PresentationDrawing[]; index:number;
} | undefined {
  for (const [index, shape] of items.entries()) {
    if (shape.id === id) return { shape, ...optionalField('parentId', parentId), siblings: items, index };
    const child = shape.children && locate(shape.children, id, shape.id);
    if (child) return child;
  }
  return undefined;
}

function updateSiblings(elements: readonly PresentationDrawing[], parentId: string | undefined, remap: (siblings: readonly PresentationDrawing[], withMeta: boolean) => readonly PresentationDrawing[], withMeta = true): readonly PresentationDrawing[] {
  if (!parentId) return remap(elements, withMeta);
  let changed = false;
  const next = elements.map(shape => {
    if (!shape.children) return shape;
    const children = shape.id === parentId ? remap(shape.children, withMeta)
      : updateSiblings(shape.children, parentId, remap, withMeta);
    if (children === shape.children) return shape;
    changed = true;
    return Object.freeze({ ...shape, children, ...(withMeta && shape.meta ? { meta: modified(shape.meta) } : {}) });
  });
  return changed ? Object.freeze(next) : elements;
}

function drawings(items: readonly PresentationDrawing[]): PresentationDrawing[] {
  return items.flatMap(item => [item, ...drawings(item.children ?? [])]);
}

function drawingGroupIdentities(ast: PresentationSnapshot, slide: PresentationSlide, { id, children, wrappers }: ReturnType<typeof groupDrawings | typeof ungroupDrawings>, grouping: boolean) {
  const previous = ast.authoredGroupShapeIdsBySlide ?? {};
  const groups = { ...previous[slide.id] };
  if (grouping) {
    groups[id] = Object.freeze([...new Set([id, ...drawings(children).flatMap(item => [item.id, ...(groups[item.id] ?? [])])])]);
  } else {
    delete groups[id];
    for (const key of Object.keys(groups)) {
      const members = groups[key];
      if (members?.includes(id)) groups[key] = Object.freeze(members.flatMap((shapeId: string) => shapeId === id
        ? [...wrappers.values()].map(wrapper => wrapper.id) : [shapeId]));
    }
    for (const [memberId, wrapper] of wrappers) {
      const member = children.find((child) => child.id === memberId);
      if (!member) throw new Error('Unknown PPTX group member ' + memberId);
      groups[wrapper.id] = Object.freeze([...new Set([wrapper.id,
        ...drawings([member]).flatMap(item => [item.id, ...(groups[item.id] ?? [])])])]);
    }
  }
  return Object.freeze({ ...previous, [slide.id]: Object.freeze(groups) });
}

function modified(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}
