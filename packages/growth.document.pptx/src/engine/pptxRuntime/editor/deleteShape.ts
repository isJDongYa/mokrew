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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { removePptxShapeTiming } from './removeShapeTiming.js';

export function deletePptxAstShape(ast: PresentationSnapshot, command: PresentationEdit) {
  const slide = ast.presentation.slides.find((candidate: PresentationSlide) => candidate.id === command.slideId);
  if (!slide) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const located = locate(slide.elements, command.shapeId);
  if (!located) throw new Error(`PPTX shape was not found: ${command.shapeId}`);
  if (command.kind === 'presentation.eraseInk' && located.shape.type !== 'ink') throw new TypeError('PPTX eraser target is not ink');
  const removed = new Set<string>();
  function collect(element: PresentationDrawing) {
    if (element.id) removed.add(element.id);
    for (const child of element.children ?? []) collect(child);
  }
  collect(located.shape);
  const models = slide.models3d?.filter((model) => model.drawingId !== undefined && removed.has(model.drawingId)) ?? [];
  for (const model of models) {
    if (!model.pairedDrawing || !model.primaryDrawingId || (model.primaryDrawingId !== model.drawingId && locate(slide.elements, model.primaryDrawingId))) {
      throw new Error('Cannot delete an ambiguous 3D model branch');
    }
    removed.add(model.primaryDrawingId);
  }
  const survivingModels = models.length ? { models3d: Object.freeze((slide.models3d ?? []).filter(model => !models.includes(model))) } : {};
  const connectorChanges = new Map<string,ConnectorChange>();
  const patchedElements = removeDrawings(slide.elements, removed, connectorChanges);
  const directElements = slide.directElements && removeDrawings(slide.directElements, removed);
  const timing = removePptxShapeTiming(slide, removed);
  const slideKey = `pptx:slide:${slide.id}`;
  const shapeKey = (id: string) => `pptx:shape:${slide.id}:${id}`;
  const removedKeys = new Set([...removed].map(shapeKey));
  const dirtyFields = Object.fromEntries(Object.entries(ast.dirtyFields).filter(([id]) => !removedKeys.has(id)));
  const authoredGroups = ast.authoredGroupShapeIdsBySlide?.[slide.id];
  const remainingGroups = authoredGroups && Object.freeze(Object.fromEntries(Object.entries(authoredGroups)
    .filter(([id]) => !removed.has(id))
    .map(([id, members]) => [id, Object.freeze(members.filter((member) => !removed.has(member)))])));
  dirtyFields[slideKey] = Object.freeze([...new Set([
    ...(dirtyFields[slideKey] ?? []), 'shapeTree', ...(timing ? ['animations'] : []),
  ])]);
  const boxes = ast.textBodiesBySlide[slide.id];
  const filterEdits = <T extends { slideId?: string; shapeId?: string }>(edits: readonly T[]) => Object.freeze(edits.filter(edit =>
    edit.slideId !== slide.id || !edit.shapeId || !removed.has(edit.shapeId)));
  const root = modified(ast.meta);
  const survivors = [...connectorChanges.keys()].map(shapeKey);
  const changedNodeIds = Object.freeze([slideKey, ...removedKeys, ...survivors]);
  const survivingAnimationIds = new Set(timing?.animations.map(item => item.id));
  const pendingMedia = ast.mediaResourceChanges?.[slide.id]?.[located.shape.id];
  const transientMedia = pendingMedia?.inserted !== undefined ? Object.freeze({
    shape:located.shape,
    changes:pendingMedia,
    assets:Object.freeze(Object.fromEntries([pendingMedia.source, pendingMedia.poster, ...(pendingMedia.captions ?? [])]
      .flatMap(item => item?.resourceId ? [[item.resourceId, ast.mediaAssets?.[item.resourceId]] as const] : []))),
  }) : undefined;
  const structuralChanges = [
    { kind:'delete', nodeId:shapeKey(located.shape.id), parentNodeId:located.parentId ? shapeKey(located.parentId) : slideKey, position:located.index },
    ...[...connectorChanges].map(([id, changed]) => ({
      kind:'property', nodeId:shapeKey(id), property:'connections', ...changed,
    })),
    ...(timing ? slide.animations.flatMap((animation, position) => survivingAnimationIds.has(animation.id) ? [] : [{
      kind:'delete', nodeId:`pptx:animation:${slide.id}:${animation.id}`, parentNodeId:slideKey + ':animations', position,
    }]) : []),
  ];
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta:root,
      presentation: Object.freeze({
        ...ast.presentation, meta:root, slides:Object.freeze(ast.presentation.slides.map((item: PresentationSlide) => item !== slide ? item
          : Object.freeze({ ...slide, ...timing, ...survivingModels, elements:patchedElements, directElements, meta:modified(slide.meta) }))),
      }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds.filter((id: string) => !removedKeys.has(id)), slideKey, ...survivors])]),
      dirtyFields: Object.freeze(dirtyFields),
      ...(remainingGroups ? { authoredGroupShapeIdsBySlide: Object.freeze({ ...ast.authoredGroupShapeIdsBySlide,
        [slide.id]: remainingGroups }) } : {}),
      ...(boxes ? { textBodiesBySlide:Object.freeze({ ...ast.textBodiesBySlide,
        [slide.id]:Object.freeze({ ...boxes, boxes:Object.freeze(Object.fromEntries(Object.entries(boxes.boxes)
          .filter(([id]) => !removed.has(id)))) }),
      }) } : {}),
      tableEdits:filterEdits(ast.tableEdits), chartDataEdits:filterEdits(ast.chartDataEdits),
      drawingEffectEdits:filterEdits(ast.drawingEffectEdits ?? []),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, Object.freeze({
        kind:'presentation.deleteShape', slideId:slide.id, shapeId:located.shape.id, ink:located.shape.type === 'ink',
        ...(located.shape.textBody?.paragraphs?.some((paragraph) => paragraph.runs.some((run) => run.math)) ? { math: true } : {}),
        ...(located.shape.zoom && !located.shape.zoom.summaryItem ?
          {alternate:located.shape.zoom.kind==='slide'?'sldZm':located.shape.zoom.kind+'Zm'} : {}),
        ...(located.shape.officeAddIn ? { alternate:'webextensionref' } : {}),
        ...(located.shape.drawingExtensions?.some((item)=>item.summary.host==='inkAlternative') ? {alternate:'contentPart'} : {}),
        ...(models.some((model: Record<string, unknown>) => model.drawingId === located.shape.id) ? { pairedModel: true } : {}),
        removedShapeIds:Object.freeze([...removed]), ...(transientMedia ? { transientMedia } : {}),
      })]),
    }),
    changed:true,
    changedNodeIds,
    reportChangedParts:true,
    structuralChanges:Object.freeze(structuralChanges.map(change => Object.freeze(change))),
    inverse:Object.freeze({ kind:'pptx.internal.restore', commandKind:command.kind }),
  });
}

function locate(elements: readonly PresentationDrawing[], id: string | undefined, parentId?: string): { shape: PresentationDrawing; index: number; parentId?: string } | undefined {
  for (const [index, shape] of elements.entries()) {
    if (shape.id === id) return { shape, index, ...optionalField('parentId', parentId) };
    if (shape.children) {
      const nested = locate(shape.children, id, shape.id);
      if (nested) return nested;
    }
  }
  return undefined;
}

type Endpoints = Pick<PresentationDrawing, 'startConnection' | 'endConnection'>;
export type ConnectorChange = {before: Endpoints; after: Endpoints};

export function removeDrawings(elements: readonly PresentationDrawing[], removed: ReadonlySet<string>, connectorChanges?: Map<string, ConnectorChange>): readonly PresentationDrawing[] {
  const next = elements.flatMap(element => {
    if (removed.has(element.id)) return [];
    const children = element.children && removeDrawings(element.children, removed, connectorChanges);
    const startConnection = element.startConnection && removed.has(element.startConnection.shapeId) ? undefined : element.startConnection;
    const endConnection = element.endConnection && removed.has(element.endConnection.shapeId) ? undefined : element.endConnection;
    const detached = startConnection !== element.startConnection || endConnection !== element.endConnection;
    if (!detached && children === element.children) return [element];
    if (detached) connectorChanges?.set(element.id, {
      before:Object.freeze(omitUndefined({ startConnection:element.startConnection, endConnection:element.endConnection })),
      after:Object.freeze(omitUndefined({ startConnection, endConnection })),
    });
    return [Object.freeze(omitUndefined({ ...element, ...(children ? { children } : {}),
      ...(detached ? { startConnection, endConnection } : {}), ...(element.meta ? { meta:modified(element.meta) } : {}),
    }))];
  });
  return next.length === elements.length && next.every((item, index: number) => item === elements[index]) ? elements : Object.freeze(next);
}

function modified(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState:'modified' });
}
