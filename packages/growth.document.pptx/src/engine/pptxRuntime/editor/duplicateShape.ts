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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { isPresentationTable, type PresentationTable } from '../presentationTypes.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { newPptxDrawingId, allocatePptxNativeId, PPTX_MAX_SHAPE_ID, pptxNativeId } from '../ast/nodeIdentity.js';
import { orderPptxModels } from '../ast/shapeTreeStructure.js';
import { copyPptxTextBodies } from './textRange.js';
import { capturePptxGroupMedia, registerPptxGroupMedia } from './groupCopyMedia.js';
import { copyPptxDrawingPictures } from './duplicatePictures.js';
import { duplicatePptxDrawingTiming } from './clipboardPaste.js';

// A duplicate has a new drawing identity immediately, before the compiler
// creates its XML. Follow this snapshot's copy operations back to the source
// on this slide. Undo and redo change that history together with the drawing.
export function retainedDrawingOwner(ast: PresentationSnapshot, slide: PresentationSlide, ids: Iterable<string, void, void>, previewOnly = false) {
  const part = ast.textBodiesBySlide?.[slide.id]?.sourcePart ?? slide.partPath;
  const records = ast.source.opaqueMarkup?.filter(item => item.partPath === part && !item.nativeWriter);
  if (!records?.length) return;
  const owners = new Set(ids);
  const edits = ast.shapeStructureEdits;
  for (let i = edits.length - 1; i >= 0; i--) {
    const edit = edits[i];
    if (edit?.kind !== 'presentation.duplicateShape' || edit.slideId !== slide.id) continue;
    for (const [original, copy] of Object.entries(edit.identities)) if (owners.has(copy)) owners.add(original);
  }
  return records.find((item) => item.previewShapeId !== undefined && owners.has(item.previewShapeId) || !previewOnly && item.shapeIds.some((id: string) => owners.has(id)));
}

// Reserve the entire selection before inserting any siblings. A connector
// may precede both its endpoints, including ones inside another group.
export function planPptxDrawingCopies(ast: PresentationSnapshot, slideId: string, roots: string[]) {
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === slideId);
  if (!slide) throw new Error(`PPTX slide was not found: ${slideId}`);
  const nodes = indexShapes(slide.elements);
  const authored = ast.authoredShapeIdsBySlide?.[slide.id] ?? [];
  const groups = ast.authoredGroupShapeIdsBySlide?.[slide.id] ?? {};
  const used = new Set(['1', ...nodes.keys(), ...authored, ...(ast.retiredIdentities.shapes[slide.id] ?? [])]);
  const ids = new Map<string, string>();
  const selections = new Map<string, { members: ReturnType<typeof indexShapes>; ids: Map<string, string> }>();
  for (const root of roots) {
    const source = nodes.get(root);
    if (!source) throw new Error('PPTX shape was not found: ' + root);
    const members = indexShapes([source.shape]);
    const sourceIds = new Set(members.keys());
    for (const id of members.keys()) for (const child of groups[id] ?? []) sourceIds.add(child);
    for (const model of slide.models3d ?? []) {
      if (!model.drawingId || !members.has(model.drawingId)) continue;
      if (!model.pairedDrawing || !model.primaryDrawingId || (model.primaryDrawingId !== model.drawingId && nodes.has(model.primaryDrawingId))) {
        throw new Error('Cannot duplicate an ambiguous 3D model branch');
      }
      sourceIds.add(model.primaryDrawingId);
    }
    const local = new Map<string, string>();
    for (const id of sourceIds) {
      if (ids.has(id) || pptxNativeId(id, 1, PPTX_MAX_SHAPE_ID) === undefined) {
        throw new Error(`PPTX drawing has no copyable native identity: ${id}`);
      }
      const next = allocatePptxNativeId(used, 1, PPTX_MAX_SHAPE_ID);
      used.add(next);
      ids.set(id, next);
      local.set(id, next);
    }
    selections.set(root, { members, ids: local });
  }
  return { selections, ids, identities: Object.freeze(Object.fromEntries(ids)), last: roots.at(-1) };
}

export function duplicatePptxAstDrawing(ast: PresentationSnapshot, command: PresentationEdit, { copyBounds, copyPlan: plan, sourceEntries }: {
  copyBounds?: PresentationDrawing['bounds']; copyPlan?: ReturnType<typeof planPptxDrawingCopies>;
  sourceEntries?: import('@mokrew/document/opc/ooxml/index').OoxmlArchiveEntries;
}) {
  if (!command.slideId || !command.shapeId) throw new TypeError('PPTX drawing copy requires slide and shape IDs');
  const append = !!plan;
  plan ??= planPptxDrawingCopies(ast, command.slideId, [command.shapeId]);
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + command.slideId);
  const nodes = indexShapes(slide.elements);
  const source = nodes.get(command.shapeId);
  const selection = plan.selections.get(command.shapeId);
  if (!source || !selection) throw new Error('Missing PPTX drawing copy source: ' + command.shapeId);
  const { members, ids } = selection;
  const copyIdentity = (id: string) => {
    const result = ids.get(id);
    if (!result) throw new Error('Missing PPTX drawing copy identity: ' + id);
    return result;
  };
  const authoredIds = ast.authoredShapeIdsBySlide?.[slide.id] ?? [];
  const authoredGroups = ast.authoredGroupShapeIdsBySlide?.[slide.id] ?? {};
  const { offsetX = 0, offsetY = 0 } = command;
  if (!Number.isSafeInteger(offsetX) || !Number.isSafeInteger(offsetY)) throw new TypeError('PPTX copy offsets must be safe integers');
  if ((offsetX || offsetY) && !source.shape.transformExplicit) throw new Error('PPTX duplicated group requires an explicit transform');
  const name = command.name ?? (append ? source.shape.name || 'Object' : (source.shape.name || 'Object') + ' (Copy)');
  if (typeof name !== 'string' || name.length === 0) throw new TypeError('PPTX copy name must be non-empty text');
  const copyId = copyIdentity(source.shape.id);
  const bounds = copyBounds ?? (offsetX || offsetY ? offsetBounds(source.shape.bounds, offsetX, offsetY) : undefined);
  const pictures = append && sourceEntries ? copyPptxDrawingPictures(ast, sourceEntries, slide, members, ids) : undefined;
  const media = capturePptxGroupMedia(ast, slide, members, ids);
  const nodeKey = (id: string) => `pptx:shape:${slide.id}:${id}`;
  const slideKey = `pptx:slide:${slide.id}`;
  const drawingCreationIds = Object.freeze(Object.fromEntries([...members.values()]
    .filter(({ shape }) => shape.drawingCreationId).map(({ shape }) => [shape.id, newPptxDrawingId()])));
  const patch = (shape: PresentationDrawing, includeMeta: boolean) : PresentationDrawing => {
    const id = copyIdentity(shape.id);
    const position = shape.id === source.shape.id
      ? { name, ...(bounds ? { bounds, transformExplicit: true } : {}) } : {};
    const endpoint = (value: PresentationDrawing['startConnection']) => {
      if (!value || !nodes.has(value.shapeId)) return undefined;
      const target = plan.ids.get(value.shapeId) ?? value.shapeId;
      return target === value.shapeId ? value : Object.freeze({ ...value, shapeId: target });
    };
    const connections = shape.type === 'connector'
      ? { startConnection: endpoint(shape.startConnection), endConnection: endpoint(shape.endConnection) } : {};
    const fill = shape.fill?.kind === 'image' && shape.fill.partPath && ast.pictureFillAssets?.[shape.fill.partPath]
      && ast.dirtyFields[nodeKey(shape.id)]?.includes('pictureFill')
      ? Object.freeze({ ...shape.fill, relationshipId: copyPictureRelationship(ast, slide, id) }) : shape.fill;
    const table = isPresentationTable(shape) ? remapTable(shape, id) : undefined;
    return Object.freeze(omitUndefined({
      ...shape, id, ...position, ...connections, ...media?.patches.get(shape.id), ...pictures?.patches.get(shape.id),
      ...(drawingCreationIds[shape.id] ? { drawingCreationId: drawingCreationIds[shape.id] } : {}),
      ...(fill !== undefined ? { fill } : {}),
      ...table,
      ...(shape.children ? { children: Object.freeze(shape.children.map(child => patch(child, includeMeta))) } : {}),
      ...(includeMeta ? { meta: createNodeMeta({ nodeId: nodeKey(id), dirtyState: 'created' }) } : {}),
    }));
  };
  const copy = patch(source.shape, true);
  const authoredNodes = indexShapes(slide.directElements ?? []);
  const authored = authoredNodes.get(source.shape.id);
  const directCopy = authored ? patch(authored.shape, false) : copy;
  const elements = insertSibling(slide.elements, source.shape.id, copy, append);
  const directElements = authored ? insertSibling(slide.directElements, source.shape.id, directCopy, append) : slide.directElements;
  const copiedText = copyPptxTextBodies(ast, slide, [source.shape]);
  const boxes = Object.freeze(Object.fromEntries([...ids].flatMap(([previous, next]) =>
    copiedText?.boxes[previous] ? [[next, copiedText.boxes[previous]]] : [])));
  const snapshot = captureShapeCopy(ast, slide, copy, directCopy, ids, nodeKey, boxes);
  const mediaSources = media && registerPptxGroupMedia(ast, slide, copy, media);
  const timeline = plan.last === command.shapeId ? duplicatePptxDrawingTiming(slide, plan.ids, ast.source.conformance) : undefined;
  const copies = (slide.models3d ?? []).flatMap(model => model.drawingId && members.has(model.drawingId) && model.primaryDrawingId
    ? [Object.freeze({ ...model, drawingId: copyIdentity(model.drawingId), primaryDrawingId: copyIdentity(model.primaryDrawingId) })] : []);
  const models = copies.length ? { models3d: orderPptxModels(elements, [...slide.models3d ?? [], ...copies]) } : {};
  const changedSlide = Object.freeze({ ...slide, elements, directElements, ...models, ...timeline, meta: modified(slide.meta) });
  const activeIds = Object.freeze([...members.keys()]);
  const changedNodeIds = Object.freeze([source.parentId ? nodeKey(source.parentId) : slideKey, ...activeIds.map(id => nodeKey(copyIdentity(id))),
    ...(timeline && source.parentId ? [slideKey] : [])]);
  const copyIds = Object.freeze([...ids.values()]);
  const copiedGroups = Object.fromEntries([...ids].flatMap(([from, to]) => authoredGroups[from]
    ? [[to, Object.freeze(authoredGroups[from].flatMap(child => ids.has(child) ? [copyIdentity(child)] : []))]] : []));
  const meta = modified(ast.meta);
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta, ...pictures?.resources,
      presentation: Object.freeze({
        ...ast.presentation, meta,
        slides: Object.freeze(ast.presentation.slides.map((item: PresentationSlide) => item === slide ? changedSlide : item)),
      }),
      ...(copiedText && Object.keys(boxes).length > 0 ? {
        textBodiesBySlide: Object.freeze({
          ...ast.textBodiesBySlide,
          [slide.id]: Object.freeze({ ...copiedText, boxes: Object.freeze({ ...ast.textBodiesBySlide[slide.id]?.boxes, ...boxes }) }),
        }),
      } : {}),
      ...(mediaSources ? {
        mediaSourcesBySlide: Object.freeze({ ...ast.mediaSourcesBySlide, [slide.id]: mediaSources }),
      } : {}),
      authoredShapeIdsBySlide: Object.freeze({
        ...ast.authoredShapeIdsBySlide, [slide.id]: Object.freeze([...authoredIds, ...copyIds]),
      }),
      authoredGroupShapeIdsBySlide: Object.freeze({
        ...ast.authoredGroupShapeIdsBySlide, [slide.id]: Object.freeze({ ...authoredGroups, ...copiedGroups }),
      }),
      ...(timeline ? { dirtyFields: Object.freeze({ ...ast.dirtyFields,
        [slideKey]: Object.freeze([...new Set([...(ast.dirtyFields[slideKey] ?? []), 'animations'])]),
      }) } : {}),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      shapeStructureEdits: Object.freeze([...ast.shapeStructureEdits, Object.freeze({
        kind: 'presentation.duplicateShape',
        slideId: slide.id,
        shapeId: source.shape.id,
        ...(copies.some(model => model.drawingId === copyId) ? { pairedModel: true } : {}),
        identities: plan.identities, drawingCreationIds, append, ...optionalField('pictures', pictures?.dependencies),
        ...optionalField('bounds', bounds),
        name,
        snapshot: media ? Object.freeze({ ...snapshot, mediaChanges: media.changes, mediaAssets: media.assets }) : snapshot,
        availableShapeIds: Object.freeze([...nodes.keys()]),
        activeShapeIds: activeIds,
      })]),
    }),
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze({
      kind: 'insert', nodeId: nodeKey(copyId),
      parentNodeId: changedNodeIds[0],
      position: append ? source.siblingCount : source.index + 1,
      copiedFromNodeId: nodeKey(source.shape.id),
    })]),
    inverse: Object.freeze({ kind: 'presentation.deleteShape', slideId: slide.id, shapeId: copyId }),
  });
}

function captureShapeCopy(ast: PresentationSnapshot, slide: PresentationSlide, copy: PresentationDrawing, directCopy: PresentationDrawing,
  ids: ReadonlyMap<string, string>, nodeKey: (id: string) => string, boxes: import('../presentation/presentationModel.js').SlideTextSource['boxes']) {
  const dirtyFields = Object.freeze(Object.fromEntries([...ids].flatMap(([previous, next]) => {
    const fields = ast.dirtyFields[nodeKey(previous)];
    return fields?.length ? [[next, fields] as const] : [];
  })));
  const retarget = <T extends Pick<PresentationEdit, 'slideId' | 'shapeId' | 'cellId' | 'startCellId' | 'table'>>(edits: readonly T[] | undefined) => Object.freeze((edits ?? []).flatMap(edit => {
    if (!edit.shapeId || edit.slideId !== slide.id) return [];
    const sourceId = edit.shapeId;
    const shapeId = ids.get(sourceId);
    if (shapeId === undefined) return [];
    const cells = Object.fromEntries((['cellId', 'startCellId'] as const).flatMap(field => edit[field] === undefined
      ? [] : [[field, remapTableId(edit[field], sourceId, shapeId)]]));
    return [Object.freeze({
      ...edit, shapeId, ...cells,
      ...(edit.table ? { table: Object.freeze({ ...edit.table, id: shapeId, ...remapTable(edit.table, shapeId) }) } : {}),
    })];
  }));
  const fills = new Set([...indexShapes([copy]).values()].map(({ shape }) => shape.fill?.kind === 'image' ? shape.fill.partPath : undefined));
  return Object.freeze({
    copy, directCopy, dirtyFields, boxes, textLinks: ast.textLinks?.[slide.id],
    textPictureAssets: Object.freeze(Object.fromEntries(Object.entries(ast.textPictureAssets ?? {})
      .filter(([, asset]) => asset.slideIds.includes(slide.id)))),
    pictureFillAssets: Object.freeze(Object.fromEntries(Object.entries(ast.pictureFillAssets ?? {}).filter(([part]) => fills.has(part)))),
    tableEdits: retarget(ast.tableEdits),
    chartDataEdits: retarget(ast.chartDataEdits),
    drawingEffectEdits: Object.freeze((ast.drawingEffectEdits ?? []).flatMap(edit => {
      const shapeId = edit.slideId === slide.id && edit.shapeId ? ids.get(edit.shapeId) : undefined;
      return shapeId ? [Object.freeze({ ...edit, shapeId })] : [];
    })),
  });
}

export type GroupCopySnapshot = ReturnType<typeof captureShapeCopy> & {
  mediaChanges?: Readonly<Record<string, import('../ast/mediaResources.js').PptxMediaChanges>>;
  mediaAssets?: PresentationSnapshot['mediaAssets'];
};

function copyPictureRelationship(ast: PresentationSnapshot, slide: PresentationSlide, shapeId: string) {
  const authoredPart = ast.textBodiesBySlide[slide.id]?.sourcePart ?? slide.partPath;
  const original = ast.importedRelationships?.[authoredPart] ?? ast.source.relationshipSets.find((set) => set.sourcePart === authoredPart)?.relationships ?? [];
  const occupied = new Set(original.map((link) => link.id));
  const stem = 'rIdMokrewCopiedFill' + shapeId;
  let candidate = stem;
  for (let i = 1; occupied.has(candidate); i += 1) candidate = stem + '_' + i;
  return candidate;
}

function remapTable(table: PresentationTable, id: string) {
  const remap = <T extends { id: string }>(node: T) => Object.freeze({ ...node, id: remapTableId(node.id, table.id, id) });
  return {
    columns: Object.freeze(table.columns.map(remap)),
    rows: Object.freeze(table.rows.map((row) => Object.freeze({ ...remap(row), cells: Object.freeze(row.cells.map(remap)) }))),
  };
}

function remapTableId(value: string, previous: string, next: string) {
  const prefix = previous + ':';
  return typeof value === 'string' && value.startsWith(prefix) ? next + ':' + value.slice(prefix.length) : value;
}

function offsetBounds(bounds: PresentationDrawing['bounds'], x: number, y: number) {
  const next = { ...bounds, x: bounds.x + x, y: bounds.y + y };
  if (!Number.isSafeInteger(next.x) || !Number.isSafeInteger(next.y)) throw new RangeError('PPTX group copy exceeds the coordinate range');
  return Object.freeze(next);
}

function indexShapes(elements: readonly PresentationDrawing[], output = new Map<string, { shape: PresentationDrawing; index: number; siblingCount: number; parentId?: string }>(), parentId?: string) {
  for (const [index, shape] of elements.entries()) {
    output.set(shape.id, { shape, ...optionalField('parentId', parentId), index, siblingCount: elements.length });
    if (shape.children) indexShapes(shape.children, output, shape.id);
  }
  return output;
}

function insertSibling(elements: readonly PresentationDrawing[], shapeId: string, copy: PresentationDrawing, append: boolean): readonly PresentationDrawing[] {
  const index = elements.findIndex(shape => shape.id === shapeId);
  if (index >= 0 && append) return Object.freeze([...elements, copy]);
  if (index >= 0) return Object.freeze([...elements.slice(0, index + 1), copy, ...elements.slice(index + 1)]);
  let changed = false;
  const output = elements.map(shape => {
    if (!shape.children) return shape;
    const children = insertSibling(shape.children, shapeId, copy, append);
    if (children === shape.children) return shape;
    changed = true;
    return Object.freeze({ ...shape, children, ...(shape.meta ? { meta: modified(shape.meta) } : {}) });
  });
  return changed ? Object.freeze(output) : elements;
}

function modified(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'created' || meta.dirtyState === 'modified' ? meta : createNodeMeta({ ...meta, dirtyState: 'modified' });
}
