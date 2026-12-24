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
import { omitUndefined, optionalField, isList } from '@mokrew/contracts/field-values';
import type { SlideEditContext } from '../presentation/editorXmlSupport.js';
import type { PresentationEdit } from '../presentationTypes.js';
import type { OoxmlRelationshipMutation, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import * as path from 'node:path';
import { randomUUID } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { groupTopLevelPptxShapes, ungroupTopLevelPptxShape } from './shapeGrouping.js';
import { createPptxTableGraphicFrame } from './tableCreation.js';
import { createPptxTableShape } from '../ast/tableCreation.js';
import {
  connectorConnectionElement, createPptxConnectorMarkup, createPptxPresetShapeMarkup, createPptxTextShapeMarkup,
} from '../ast/drawingCreation.js';
import { createPptxPictureMarkup, preparePptxPictureInput, removePptxPictureSources, writePptxPictureSourceMarkup } from '../ast/pictureCreation.js';
import { arrangeTopLevelPptxShapes } from './shapeArrangement.js';
import './transitionValidation.js';
import { writePptxDrawingOrder } from './shapeOrderWriteback.js';
import { isPptxImageMimeType, PPTX_MEDIA_TRACK_RELATIONSHIP } from './editorConstants.js';
import { IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, MEDIA_NARRATION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import {
  slideEditContext, requiredShape, assertShapeUnlocked, assertShapeArrangementUnlocked, allShapeNodes,
  shapeIdentity, validateBounds, allocateShapeId, allocateRelationshipId, allocatePart, relativeTarget,
  deletePart, insertBeforeNamedChildren, findParent, removeNode, elementChildren,
  elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants,
  firstDescendant, attribute, validatedId, nonemptyString, string, safeInteger, nonnegativeInteger,
  nonnegativeFinite,
} from './editorXmlSupport.js';
import { mediaShapeKind, removeAnimationsForShape } from './editorAnimationComments.js';
import { appendPptxCaptionMarkup, createPptxMediaExtension, createPptxMediaPicture } from './mediaMarkup.js';
import {
  audioBytes,
  imageBytes,
  isExclusivelyReferencedBy,
  ownedShapeRelationship,
  relationshipAttributeValue,
  relationshipReferences,
  videoBytes,
} from './editorSlideLifecycle.js';
import { referencedPptxRelationshipIds } from './editorXmlSupport.js';
import { powerpoint2010Media } from './editorXmlSupport.js';
import { PPTX_SVG_MIME, fitPptxPicture } from './pictureResources.js';
import { retainPptxCompatibilityBranches } from './compatibilityWriteback.js';
import { detachedPptxChartWorkbooks, isPptxChartRelationship } from './ownedChartParts.js';
import { addInRelationship } from '../ast/slideAlternatives.js';
import { PPTX_INK_MIME } from '../ast/ink.js';
export function applyPptxDeleteShapeEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const original = entries.get(context.slide.partPath);
  if (!original) throw new Error('PPTX slide XML is missing');
  const source = new Map([[context.slide.partPath, original]]);
  const target = requiredShape(context.slideRoot, command.shapeId);
  const shapeId = shapeIdentity(target);
  const relationshipIds = relationshipReferences(target);
  const parent = findParent(context.slideRoot, target);
  if (!parent) throw new Error(`PPTX shape parent was not found: ${command.shapeId}`);
  removeNode(parent, target);
  detachConnectorEndpoints(context.slideRoot, shapeId);
  removeAnimationsForShape(context.slideRoot, shapeId);
  removeUnusedPptxDeletedShapeRelationships(context, relationshipIds);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  retainPptxCompatibilityBranches(source, entries);
}

export function removeUnusedPptxDeletedShapeRelationships(context: SlideEditContext, relationshipIds: string[]) {
  const { entries } = context;
  const model = context.inspection.packageModel;
  const linkTypes = new Set(['hyperlink', 'slide'].map(kind => context.inspection.profile.documentRelationships + '/' + kind));
  const diagramTypes = new Set(['diagramData','diagramLayout','diagramQuickStyle','diagramColors']
    .map(kind => context.inspection.profile.documentRelationships + '/' + kind));
  const remainingReferences = new Set(relationshipReferences(context.slideRoot));
  const removableRelationships = relationshipIds
    .filter((id: string) => !remainingReferences.has(id))
    .map((id: string) => context.slide.relationships.find((relationship) => relationship.id === id))
    .filter(relationship => relationship !== undefined)
    .filter(relationship => (linkTypes.has(relationship.type) || diagramTypes.has(relationship.type)
        || ownedShapeRelationship(relationship) || relationship.type===addInRelationship || relationship.type === PPTX_MEDIA_TRACK_RELATIONSHIP
        || relationship.type.endsWith('/customXml') && relationship.targetMode === 'Internal'
          && ooxmlContentTypeForPart(model.contentTypes, relationship.resolvedTarget) === PPTX_INK_MIME));
  if (removableRelationships.length > 0) {
    const removeIds = new Set(removableRelationships.map(({ id }) => id));
    const owned = removableRelationships.filter(relation => relation.targetMode === 'Internal' && !linkTypes.has(relation.type)
      && !model.relationshipSets.some(({ sourcePart, relationships }) => relationships.some((other) =>
        other.targetMode === 'Internal' && other.resolvedTarget === relation.resolvedTarget
        && (sourcePart !== context.slide.partPath || !removeIds.has(other.id)))));
    const charts = owned.filter(relation => isPptxChartRelationship(relation.type)).map(relation => relation.resolvedTarget);
    const targets = new Set(owned.map(relation => relation.resolvedTarget));
    for (const part of detachedPptxChartWorkbooks(model, charts, targets)) targets.add(part);
    const diagramRoots = owned.filter(relation => relation.type===addInRelationship || diagramTypes.has(relation.type) || relation.type.endsWith('/diagramDrawing'));
    addDetachedDiagramParts(model, diagramRoots.map(relation => relation.resolvedTarget), targets, context.slide.partPath, removeIds);
    updateOoxmlRelationships(entries, context.slide.partPath, { removeIds: [...removeIds] });
    for (const target of targets) deletePart(entries, target);
    if (targets.size) updateOoxmlContentTypes(entries, {
      overrides: Object.fromEntries([...targets].map(part => [part, null])), cleanupOrphans: true, cleanupUnusedDefaults: true,
    });
  }
}

function addDetachedDiagramParts(model: Parameters<typeof pptxRelationshipsFor>[0], roots: readonly string[], removed: Set<string>, slidePart: string, removeIds: Set<string>) {
  // Diagrams may own cache drawings. Images or add-in snapshots may
  // also be shared by other diagrams and ordinary slide drawings.
  if (!roots.length) return;
  const pending = new Set(roots);
  const dependencies = new Set<string>();
  for (const owner of pending) {
    for (const relationship of pptxRelationshipsFor(model, owner)) {
      const { resolvedTarget, targetMode, type } = relationship;
      if (targetMode !== 'Internal' || !resolvedTarget) continue;
      if (type.endsWith('/diagramDrawing')) {
        pending.add(resolvedTarget);
        dependencies.add(resolvedTarget);
      } else if (type.endsWith('/image')) dependencies.add(resolvedTarget);
    }
  }
  let previous: number;
  do {
    previous = removed.size;
    for (const target of dependencies) {
      const retained = model.relationshipSets.some(({ sourcePart, relationships }) =>
        !removed.has(sourcePart) && relationships.some((relation) => relation.targetMode === 'Internal'
          && relation.resolvedTarget === target && (sourcePart !== slidePart || !removeIds.has(relation.id))));
      if (!retained) removed.add(target);
    }
  } while (removed.size !== previous);
}

export function applyPptxConnectorConnectionsEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const connector = requiredShape(context.slideRoot, command.shapeId);
  if (connector.name.localName !== 'cxnSp') {
    throw new TypeError(`PPTX connector endpoint editing requires a cxnSp shape: ${command.shapeId}`);
  }
  assertShapeUnlocked(connector, 'noEditPoints', 'connector endpoint editing');
  const connectorId = shapeIdentity(connector);
  const start = validatedConnectorConnection(context.slideRoot, connectorId, command.startConnection, 'startConnection');
  const end = validatedConnectorConnection(context.slideRoot, connectorId, command.endConnection, 'endConnection');
  const nonVisual = firstDescendant(connector, 'cNvCxnSpPr');
  if (!nonVisual) throw new Error(`PPTX connector non-visual properties are missing: ${connectorId}`);
  nonVisual.children = nonVisual.children.filter((child) => (
    child.kind !== 'element' || !['stCxn', 'endCxn'].includes(child.name.localName)
  ));
  if (start) insertBeforeNamedChildren(nonVisual, connectorConnectionElement('stCxn', start, context.inspection.profile), ['extLst']);
  if (end) insertBeforeNamedChildren(nonVisual, connectorConnectionElement('endCxn', end, context.inspection.profile), ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function validatedConnectorConnection(slideRoot: OoxmlXmlElement, connectorId: string, value: PresentationEdit['startConnection'], field: string) {
  if (value === null) return null;
  if (!value || typeof value !== 'object' || isList(value)) {
    throw new TypeError(`PPTX ${field} must be a connection object or null`);
  }
  const targetShapeId = validatedId(value.shapeId, `${field}.shapeId`);
  if (targetShapeId === connectorId) throw new TypeError(`PPTX ${field} cannot target its own connector shape`);
  requiredShape(slideRoot, targetShapeId);
  return Object.freeze({ shapeId: targetShapeId, index: nonnegativeInteger(value.index, `${field}.index`) });
}

export function applyPptxShapeStructureEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const shapes = topLevelShapeNodes(shapeTree);
  if (command.kind === 'presentation.alignShapes' || command.kind === 'presentation.distributeShapes'
    || command.kind === 'presentation.translateShapes' || command.kind === 'presentation.scaleShapes'
    || command.kind === 'presentation.rotateShapes') {
    assertShapeArrangementUnlocked(shapes, command);
    arrangeTopLevelPptxShapes({ shapes, command });
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  if (command.kind === 'presentation.groupShapes') {
    if (!isList(command.shapeIds) || command.shapeIds.length < 2) throw new TypeError('PPTX grouping requires at least two shape identities');
    const selection = command.shapeIds.map((id: string) => requiredShape(context.slideRoot, id));
    const parent = findParent(context.slideRoot, selection[0]);
    if (!parent || !['spTree', 'grpSp'].includes(parent.name.localName) || selection.some(shape => !parent.children.includes(shape))) {
      throw new Error('PPTX grouping requires objects from the same drawing parent');
    }
    for (const shape of selection) assertShapeUnlocked(shape, 'noGrp', 'grouping');
    groupTopLevelPptxShapes({
      slideRoot: context.slideRoot,
      shapeTree: parent,
      shapes: topLevelShapeNodes(parent),
      profile: context.inspection.profile,
      command,
      allocateShapeId,
    });
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  if (command.kind === 'presentation.reorderShape') {
    if (!command.shapeId) throw new TypeError('Missing PPTX shape ID for reordering');
    if (command.position !== undefined && typeof command.position !== 'number') throw new TypeError('Invalid PPTX shape position');
    if (writePptxDrawingOrder(context.slideRoot, omitUndefined({ ...command, shapeId: command.shapeId, position: command.position }))) {
      writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    }
    return;
  }
  if (command.kind === 'presentation.ungroupShape') {
    const group = requiredShape(context.slideRoot, command.shapeId);
    const parent = findParent(context.slideRoot, group);
    if (!parent || !['spTree', 'grpSp'].includes(parent.name.localName)) throw new Error('PPTX group has no drawing parent');
    assertShapeUnlocked(group, 'noUngrp', 'ungrouping');
    ungroupTopLevelPptxShape({ slideRoot: context.slideRoot, shapeTree: parent, group, removeAnimationsForShape });
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  const target = shapes.find((shape) => shapeIdentity(shape) === validatedId(command.shapeId, 'shapeId'));
  if (!target) throw new Error(`PPTX top-level shape was not found: ${command.shapeId}`);
  if (command.kind === 'presentation.duplicateShape') {
    const duplicate = cloneOoxmlNode(target);
    remapDuplicatedShapeIdentities(context.slideRoot, duplicate);
    const identity = firstDescendant(duplicate, 'cNvPr');
  if (!identity) throw new Error('PPTX duplicate shape has no identity');
    const sourceName = attribute(firstDescendant(target, 'cNvPr'), 'name') || 'Object';
    setOoxmlAttribute(identity, ooxmlName('', 'name', ''), command.name === undefined
      ? `${sourceName} (Copy)`
      : nonemptyString(command.name, 'name'));
    translateDuplicatedShape(
      duplicate,
      command.offsetX === undefined ? 0 : safeInteger(command.offsetX, 'offsetX'),
      command.offsetY === undefined ? 0 : safeInteger(command.offsetY, 'offsetY'),
    );
    shapeTree.children.splice(shapeTree.children.indexOf(target) + 1, 0, duplicate);
  } else throw new Error(`Unsupported PPTX shape structure command: ${command.kind}`);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function topLevelShapeNodes(shapeTree: OoxmlXmlElement) {
  return elementChildren(shapeTree).filter(({ name }) => ['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].includes(name.localName));
}

function remapDuplicatedShapeIdentities(slideRoot: OoxmlXmlElement | undefined, duplicate: OoxmlXmlElement) {
  const used = new Set(allShapeNodes(slideRoot).map(shapeIdentity));
  const identities = descendants(duplicate, 'cNvPr');
  const remapped = new Map<string,string>();
  let next = Math.max(1, ...[...used].map(Number).filter(Number.isSafeInteger)) + 1;
  for (const identity of identities) {
    const previous = attribute(identity, 'id') ?? '';
    while (used.has(String(next))) next += 1;
    const value = String(next);
    next += 1;
    used.add(value);
    if (previous) remapped.set(previous, value);
    setOoxmlAttribute(identity, ooxmlName('', 'id', ''), value);
  }
  for (const connection of allDescendants(duplicate).filter(({ name }) => ['stCxn', 'endCxn'].includes(name.localName))) {
    const previous = attribute(connection, 'id');
    if (previous && remapped.has(previous)) setOoxmlAttribute(connection, ooxmlName('', 'id', ''), remapped.get(previous));
  }
}

function detachConnectorEndpoints(slideRoot: OoxmlXmlElement | undefined, deletedShapeId: string) {
  const endpoints = allDescendants(slideRoot).filter((node: OoxmlXmlElement) => (
    ['stCxn', 'endCxn'].includes(node.name.localName)
    && attribute(node, 'id') === deletedShapeId
  ));
  for (const endpoint of endpoints) {
    const parent = findParent(slideRoot, endpoint);
    if (!parent) throw new Error(`PPTX connector endpoint parent was not found for shape: ${deletedShapeId}`);
    removeNode(parent, endpoint);
  }
}

function translateDuplicatedShape(shape: OoxmlXmlElement, offsetX: number, offsetY: number) {
  if (offsetX === 0 && offsetY === 0) return;
  const transform = firstDescendant(shape, 'xfrm');
  const offset = firstChild(transform, 'off');
  if (!offset) throw new Error('PPTX duplicated shape requires an explicit transform when an offset is requested');
  const x = safeInteger(Number(attribute(offset, 'x') ?? 0), 'shape x');
  const y = safeInteger(Number(attribute(offset, 'y') ?? 0), 'shape y');
  setOoxmlAttribute(offset, ooxmlName('', 'x', ''), String(x + offsetX));
  setOoxmlAttribute(offset, ooxmlName('', 'y', ''), String(y + offsetY));
}

export function applyPptxAddTextShapeEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  insertDrawingMarkup(entries, command, createPptxTextShapeMarkup);
}

export function applyPptxAddShapeEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  insertDrawingMarkup(entries, command, createPptxPresetShapeMarkup);
}

export function applyPptxAddConnectorEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  insertDrawingMarkup(entries, command, (profile, shapeId, edit, slideRoot) => {
    const start = validatedConnectorConnection(slideRoot, shapeId, edit.startConnection ?? null, 'startConnection');
    const end = validatedConnectorConnection(slideRoot, shapeId, edit.endConnection ?? null, 'endConnection');
    return createPptxConnectorMarkup(profile, shapeId, edit, start, end);
  });
}

function insertDrawingMarkup(entries: Map<string, Uint8Array>, command: PresentationEdit, makeShape: (profile: SlideEditContext['inspection']['profile'], id: string, command: PresentationEdit, root: OoxmlXmlElement) => OoxmlXmlElement) {
  const context = slideEditContext(entries, command.slideId);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const shapeId = allocateShapeId(context.slideRoot, command.shapeId);
  const shape = makeShape(context.inspection.profile, shapeId, command, context.slideRoot);
  insertBeforeNamedChildren(shapeTree, shape, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxAddTableEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const bounds = validateBounds(command.bounds);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const shapeId = allocateShapeId(context.slideRoot, command.shapeId);
  const { profile } = context.inspection;
  const name = command.name === undefined ? `Table ${shapeId}` : nonemptyString(command.name, 'name');
  const table = createPptxTableGraphicFrame(profile, createPptxTableShape(shapeId, name, bounds,
    command.rows, command.columns, command.cells, profile.conformance === 'strict'));
  const extensionIndex = shapeTree.children.findIndex((child) => child.kind === 'element' && child.name.localName === 'extLst');
  if (extensionIndex < 0) shapeTree.children.push(table);
  else shapeTree.children.splice(extensionIndex, 0, table);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxAddImageEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const slot = validateBounds(command.bounds);
  const image = preparePptxPictureInput(command);
  const bounds = command.fitImage === true ? fitPptxPicture(slot, image.dimensions) : slot;
  const shapeId = allocateShapeId(context.slideRoot, command.shapeId);
  const profile = context.inspection.profile;
  const a = profile.drawingml;
  const blip = ooxmlElement(ooxmlName('a', 'blip', a));
  writePictureSources(entries, context, blip, image);
  const picture = createPptxPictureMarkup(profile, {
    id: shapeId, name: nonemptyString(command.name, 'name'), bounds,
    ...optionalField('description', command.alt ? string(command.alt, 'alt') : undefined),
  }, blip);
  insertBeforeNamedChildren(shapeTree, picture, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return shapeId;
}

function writePictureSources(entries: Map<string, Uint8Array>, context: SlideEditContext, blip: OoxmlXmlElement, image: ReturnType<typeof preparePptxPictureInput>) {
  const profile = context.inspection.profile;
  const directory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const relationships: OoxmlRelationshipMutation[] = [...context.slide.relationships];
  const additions: OoxmlRelationshipMutation[] = [];
  const store = (bytes: Uint8Array, mimeType: string, extension: string) => {
    const part = allocatePart(entries, directory, 'image', `.${extension}`);
    entries.set(part, bytes);
    const defaultType = ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, part);
    if (defaultType !== mimeType) updateOoxmlContentTypes(entries, defaultType
      ? { overrides: { [part]: mimeType } } : { defaults: { [extension]: mimeType } });
    const id = allocateRelationshipId(relationships);
    const relationship: OoxmlRelationshipMutation = { id, type: `${profile.documentRelationships}/image`,
      target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal' };
    relationships.push(relationship);
    additions.push(relationship);
    return id;
  };
  const fallbackId = store(image.bytes, image.mimeType, IMAGE_FORMATS[image.mimeType]);
  const vectorId = image.svg ? store(image.svg, PPTX_SVG_MIME, 'svg') : undefined;
  writePptxPictureSourceMarkup(blip, profile, fallbackId, vectorId);
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: additions });
}

export function applyPptxAddVideoEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  applyPptxAddMediaEdit(entries, command, {
    formats: VIDEO_FORMATS, bytes: videoBytes, relationshipKind: 'video', stem: 'video',
  });
}

export function applyPptxAddAudioEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  applyPptxAddMediaEdit(entries, command, {
    formats: AUDIO_FORMATS, bytes: audioBytes, relationshipKind: 'audio', stem: 'audio',
  });
}

type MediaInput = {
  formats: Readonly<Record<string, string>>;
  bytes: (command: PresentationEdit) => Uint8Array;
  stem: string;
  relationshipKind: 'audio' | 'video';
};
function applyPptxAddMediaEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, media: MediaInput) {
  const context = slideEditContext(entries, command.slideId);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const bounds = validateBounds(command.bounds);
  const bytes = media.bytes(command);
  if (!command.mimeType) throw new TypeError('PPTX media MIME type is required');
  const extension = media.formats[command.mimeType];
  if (!extension) throw new TypeError('Unsupported PPTX media MIME type');
  const mediaDirectory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const mediaPart = allocatePart(entries, mediaDirectory, media.stem, `.${extension}`);
  entries.set(mediaPart, bytes);
  updateOoxmlContentTypes(entries, { defaults: { [extension]: command.mimeType } });
  const relationshipId = allocateRelationshipId(context.slide.relationships);
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: relationshipId,
    type: `${context.inspection.profile.documentRelationships}/${media.relationshipKind}`,
    target: relativeTarget(context.slide.partPath, mediaPart),
    targetMode: 'Internal',
  }] });
  const shapeId = allocateShapeId(context.slideRoot, command.shapeId);
  const picture = createPptxMediaPicture(context.inspection.profile, {
    id: shapeId, type: media.relationshipKind, bounds, relationshipId,
    name: nonemptyString(command.name, 'name'),
    ...optionalField('description', command.alt ? string(command.alt, 'alt') : undefined),
  });
  shapeTree.children.push(picture);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxReplaceImageEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  const blip = pictureBlip(context, picture);
  if (command.sourceResource !== undefined || command.sourceHash !== undefined) {
    assertShapeUnlocked(picture, 'noSelect', 'picture processing');
    assertShapeUnlocked(picture, 'noCrop', 'picture processing');
    const id = relationshipAttributeValue(blip, 'embed');
    const source = context.slide.relationships.find((item) => item.id === id && item.targetMode === 'Internal' && item.type.endsWith('/image'));
    const data = source && entries.get(source.resolvedTarget);
    if (!data || source.resolvedTarget !== command.sourceResource || sha256Hex(data) !== command.sourceHash
      || relationshipAttributeValue(blip,'link') || firstDescendant(blip,'svgBlip') || firstDescendant(blip,'imgProps')) {
      throw new Error('PPTX picture source changed or has unsupported alternate data');
    }
  }
  const image = preparePptxPictureInput(command);
  const oldIds = removePptxPictureSources(blip);
  writePictureSources(entries, context, blip, image);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  retirePictureResources(context, oldIds);
  return shapeIdentity(picture);
}

function pictureBlip(context: SlideEditContext, picture: OoxmlXmlElement) {
  const namespace = context.inspection.profile;
  const blipFill = firstChildInNamespace(picture, 'blipFill', namespace.presentationml);
  const blip = firstChildInNamespace(blipFill, 'blip', namespace.drawingml);
  const nonVisual = firstChild(firstChild(picture, 'nvPicPr'), 'nvPr');
  const media = ['audioFile', 'videoFile', 'quickTimeFile', 'media'].some(name => firstDescendant(nonVisual, name));
  if (picture.name.localName !== 'pic' || !blip || media) {
    throw new TypeError(`PPTX shape is not a still image: ${shapeIdentity(picture)}`);
  }
  return blip;
}

function retirePictureResources(context: SlideEditContext, ids: (string)[]) {
  const references = referencedPptxRelationshipIds(context.slideRoot);
  const removed = context.slide.relationships.filter((item) => ids.includes(item.id) && !references.has(item.id)
    && item.type.endsWith('/image'));
  if (!removed.length) return;
  const removedIds = new Set(removed.map(({ id }: { id: string }) => id));
  updateOoxmlRelationships(context.entries, context.slide.partPath, { removeIds: [...removedIds] });
  const retained = context.inspection.packageModel.relationshipSets.flatMap(({ sourcePart, relationships }) => relationships
    .filter((item) => item.targetMode === 'Internal' && (sourcePart !== context.slide.partPath || !removedIds.has(item.id)))
    .map(({ resolvedTarget }) => resolvedTarget));
  const unused = new Set(removed.filter((item) => item.targetMode === 'Internal' && !retained.includes(item.resolvedTarget))
    .map(({ resolvedTarget }) => resolvedTarget));
  for (const part of unused) deletePart(context.entries, part);
  if (unused.size) updateOoxmlContentTypes(context.entries, {
    overrides: Object.fromEntries([...unused].map(part => [part, null])), cleanupOrphans: true, cleanupUnusedDefaults: true,
  });
}

export function applyPptxReplaceVideoEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  applyPptxReplaceMediaEdit(entries, command, {
    formats: VIDEO_FORMATS,
    bytes: videoBytes,
    elementNames: ['videoFile', 'quickTimeFile', 'media'],
    relationshipKinds: ['media', 'video'],
    relationshipKind: 'video',
    stem: 'video',
    label: 'video',
  });
}

export function applyPptxReplaceAudioEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  applyPptxReplaceMediaEdit(entries, command, {
    formats: AUDIO_FORMATS,
    bytes: audioBytes,
    elementNames: ['audioFile', 'media'],
    relationshipKinds: ['audio', 'media'],
    relationshipKind: 'audio',
    stem: 'audio',
    label: 'audio',
  });
}

export function applyPptxMediaPosterEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  mediaShapeKind(context, picture);
  const blipFill = firstChild(picture, 'blipFill');
  const blip = firstChild(blipFill, 'blip');
  if (!blip) throw new Error(`PPTX media shape has no poster blip: ${command.shapeId}`);
  const previousRelationshipId = relationshipAttributeValue(blip, 'embed')
    ?? relationshipAttributeValue(blip, 'link');

  if (command.poster === null) {
    setOoxmlAttribute(blip, ooxmlName('r', 'embed', context.inspection.profile.relationshipAttributes), undefined);
    setOoxmlAttribute(blip, ooxmlName('r', 'link', context.inspection.profile.relationshipAttributes), undefined);
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    removeUnusedPptxResourceRelationship(context, previousRelationshipId);
    return;
  }
  if (!command.poster || typeof command.poster !== 'object' || isList(command.poster)) {
    throw new TypeError('PPTX media poster must be an image object or null');
  }
  const bytes = imageBytes(command.poster);
  if (!isPptxImageMimeType(command.poster.mimeType)) throw new TypeError('PPTX media poster image format is unsupported');
  const extension = IMAGE_FORMATS[command.poster.mimeType];
  const mediaDirectory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const mediaPart = allocatePart(entries, mediaDirectory, 'image', `.${extension}`);
  const relationshipId = allocateRelationshipId(context.slide.relationships);
  entries.set(mediaPart, bytes);
  updateOoxmlContentTypes(entries, { defaults: { [extension]: command.poster.mimeType } });
  setOoxmlAttribute(blip, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), context.inspection.profile.relationshipAttributes);
  setOoxmlAttribute(blip, ooxmlName('r', 'embed', context.inspection.profile.relationshipAttributes), relationshipId);
  setOoxmlAttribute(blip, ooxmlName('r', 'link', context.inspection.profile.relationshipAttributes), undefined);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: relationshipId,
    type: `${context.inspection.profile.documentRelationships}/image`,
    target: relativeTarget(context.slide.partPath, mediaPart),
    targetMode: 'Internal',
  }] });
  removeUnusedPptxResourceRelationship(context, previousRelationshipId);
}

export function applyPptxAddMediaCaptionEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  if (mediaShapeKind(context, picture) !== 'video') throw new TypeError('PPTX captions require a video shape');
  const label = nonemptyString(command.label, 'caption label');
  const language = command.language === undefined ? undefined : Intl.getCanonicalLocales(command.language)[0];
  if (label.length > 256 || /[\u0000-\u001f]/u.test(label)) throw new TypeError('PPTX caption label is invalid');
  if (typeof command.dataBase64 !== 'string' || command.dataBase64.length > 1_400_000) {
    throw new TypeError('PPTX caption data must contain at most 1 MiB of UTF-8 WebVTT');
  }
  const bytes = Buffer.from(command.dataBase64, 'base64');
  const source = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  if (bytes.length > 1024 * 1024 || bytes.toString('base64') !== command.dataBase64
    || !/^WEBVTT(?:[ \t][^\r\n]*)?(?:\r\n|\r|\n|$)/u.test(source)) throw new TypeError('PPTX caption must be a WebVTT file');
  const profile = context.inspection.profile;
  const media = powerpoint2010Media(picture) ?? createPowerpoint2010Media(context, picture);
  const part = allocatePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media'), 'caption', '.vtt');
  const relationships = pptxRelationshipsFor(inspectPptxPackage(entries).packageModel, context.slide.partPath);
  const id = allocateRelationshipId(relationships);
  appendPptxCaptionMarkup(profile, picture, media, { id: '{' + randomUUID().toUpperCase() + '}', label, ...optionalField('language', language), relationshipId: id });
  entries.set(part, bytes);
  updateOoxmlContentTypes(entries, { overrides: { [part]: 'text/vtt' } });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id, type: PPTX_MEDIA_TRACK_RELATIONSHIP, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal',
  }] });
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return shapeIdentity(picture);
}

export function applyPptxMediaNarrationEdit(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, value: boolean | undefined) {
  const context = slideEditContext(entries, slideId);
  const picture = requiredShape(context.slideRoot, shapeId);
  if (mediaShapeKind(context, picture) !== 'audio') throw new TypeError('PPTX narration applies only to audio');
  const pml = picture.name.namespaceUri;
  const owner = firstChildInNamespace(firstChildInNamespace(picture, 'nvPicPr', pml), 'nvPr', pml);
  if (!owner) throw new Error('Missing PPTX non-visual media properties');
  const list = firstChildInNamespace(owner, 'extLst', pml) ?? ooxmlElement(ooxmlName(owner.name.prefix, 'extLst', pml));
  const matches = elementChildrenInNamespace(list, 'ext', pml).filter(ext => attribute(ext, 'uri')?.toUpperCase() === MEDIA_NARRATION_URI);
  const slot = matches[0] ?? ooxmlElement(ooxmlName(list.name.prefix, 'ext', pml),
    [{ name:ooxmlName('', 'uri', ''), value:MEDIA_NARRATION_URI }]);
  const ns = OOXML_NAMESPACE.powerpoint2012;
  const flags = elementChildrenInNamespace(slot, 'isNarration', ns);
  if (matches.length > 1 || flags.length > 1 || (matches.length && !flags.length)) {
    throw new Error('Ambiguous PPTX audio narration extension');
  }
  const flag = flags[0] ?? ooxmlElement(ooxmlName('p15', 'isNarration', ns),
    [{ name:ooxmlName('xmlns', 'p15', OOXML_NAMESPACE.xmlns), value:ns }]);
  setOoxmlAttribute(flag, ooxmlName('', 'val', ''), value ? '1' : '0');
  if (!flags.length) slot.children.push(flag);
  if (!matches.length) list.children.push(slot);
  if (!owner.children.includes(list)) owner.children.push(list);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxMediaTrimEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  mediaShapeKind(context, picture);
  let media = powerpoint2010Media(picture);
  if (command.fade !== undefined) {
    const existing = firstChild(media,'fade');
    if (command.fade === null) {
      if (existing) removeNode(media, existing);
    } else {
      if (!media) media = createPowerpoint2010Media(context, picture);
      const replacement = ooxmlElement(ooxmlName('p14', 'fade', OOXML_NAMESPACE.powerpoint2010), [
        { name:ooxmlName('', 'in', ''), value:String(nonnegativeFinite(command.fade.inMs, 'fade.inMs')) },
        { name:ooxmlName('', 'out', ''), value:String(nonnegativeFinite(command.fade.outMs, 'fade.outMs')) },
      ]);
      if (existing) media.children.splice(media.children.indexOf(existing),1,replacement);
      else insertBeforeNamedChildren(media,replacement,['bmkLst','extLst']);
    }
    if (command.trim === undefined) {
      writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
      return;
    }
  }
  if (command.trim === null) {
    const trim = firstChild(media, 'trim');
    if (trim) removeNode(media, trim);
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  if (!command.trim || typeof command.trim !== 'object' || isList(command.trim)) {
    throw new TypeError('PPTX media trim must be an object or null');
  }
  const startMs = nonnegativeFinite(command.trim.startMs, 'trim.startMs');
  const endMs = nonnegativeFinite(command.trim.endMs, 'trim.endMs');
  if (!media) media = createPowerpoint2010Media(context, picture);
  const attributes = [
    { name: ooxmlName('', 'st', ''), value: String(startMs) },
    { name: ooxmlName('', 'end', ''), value: String(endMs) },
  ];
  const replacement = ooxmlElement(ooxmlName('p14', 'trim', OOXML_NAMESPACE.powerpoint2010), attributes);
  const existing = firstChild(media, 'trim');
  if (existing) media.children.splice(media.children.indexOf(existing), 1, replacement);
  else insertBeforeNamedChildren(media, replacement, ['fade', 'bmkLst', 'extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxMediaBookmarksEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  mediaShapeKind(context, picture);
  if (!isList(command.bookmarks)) throw new TypeError('PPTX media bookmarks must be an array');
  if (command.bookmarks.length > 1_000) throw new RangeError('PPTX media cannot have more than 1,000 bookmarks');
  const bookmarks = command.bookmarks.map((bookmark: NonNullable<PresentationEdit['bookmarks']>[number], index: number) => {
    if (!bookmark || typeof bookmark !== 'object' || isList(bookmark)) {
      throw new TypeError(`PPTX media bookmark ${index + 1} must be an object`);
    }
    return {
      name: nonemptyString(bookmark.name, `media bookmark ${index + 1} name`),
      timeMs: nonnegativeFinite(bookmark.timeMs, `media bookmark ${index + 1} timeMs`),
    };
  });
  if (new Set(bookmarks.map(({ name }) => name)).size !== bookmarks.length) {
    throw new Error('PPTX media bookmark names must be unique');
  }
  if (new Set(bookmarks.map(({ timeMs }) => timeMs)).size !== bookmarks.length) {
    throw new Error('PPTX media bookmark times must be unique');
  }
  assertReferencedMediaBookmarksRemain(context.slideRoot, validatedId(command.shapeId, 'shapeId'), bookmarks);
  let media = powerpoint2010Media(picture);
  const existing = firstChild(media, 'bmkLst');
  if (bookmarks.length === 0) {
    if (existing) removeNode(media, existing);
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  if (!media) media = createPowerpoint2010Media(context, picture);
  const replacement = ooxmlElement(ooxmlName('p14', 'bmkLst', OOXML_NAMESPACE.powerpoint2010), [], bookmarks.map((bookmark) => (
    ooxmlElement(ooxmlName('p14', 'bmk', OOXML_NAMESPACE.powerpoint2010), [
      { name: ooxmlName('', 'name', ''), value: bookmark.name },
      { name: ooxmlName('', 'time', ''), value: String(bookmark.timeMs) },
    ])
  )));
  const current = firstChild(media, 'bmkLst');
  if (current) media.children.splice(media.children.indexOf(current), 1, replacement);
  else insertBeforeNamedChildren(media, replacement, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function assertReferencedMediaBookmarksRemain(slideRoot: OoxmlXmlElement, mediaShapeId: string, bookmarks: readonly { name: string; timeMs: number }[]) {
  const retainedNames = new Set(bookmarks.map(({ name }) => name));
  const timing = firstChild(slideRoot, 'timing');
  const referencedNames = allDescendants(timing).flatMap((candidate) => (
    candidate.name.localName === 'bmkTgt'
      && candidate.name.namespaceUri === OOXML_NAMESPACE.powerpoint2010
      && attribute(candidate, 'spid') === mediaShapeId
      ? [attribute(candidate, 'bmkName')]
      : []
  ));
  const missingName = referencedNames.find((name) => name !== undefined && !retainedNames.has(name));
  if (missingName !== undefined) {
    throw new Error(`PPTX media bookmark is still referenced by an animation: ${missingName}`);
  }
}

function createPowerpoint2010Media(context: SlideEditContext, picture: OoxmlXmlElement) {
  const sourceElement = ['audioFile', 'videoFile', 'quickTimeFile']
    .map((localName) => firstDescendant(picture, localName))
    .find(Boolean);
  const sourceRelationshipId = relationshipReferences(sourceElement)[0];
  const sourceRelationship = context.slide.relationships.find(({ id }: { id: string }) => id === sourceRelationshipId);
  if (!sourceRelationship) throw new Error(`PPTX media source relationship is missing: ${shapeIdentity(picture)}`);
  const relationshipId = allocateRelationshipId(context.slide.relationships);
  updateOoxmlRelationships(context.entries, context.slide.partPath, { upsert: [{
    id: relationshipId,
    type: MEDIA_RELATIONSHIP_TYPE,
    target: sourceRelationship.target,
    targetMode: sourceRelationship.targetMode,
  }] });
  return createPptxMediaExtension(context.inspection.profile, picture, relationshipId, sourceRelationship.targetMode === 'External');
}

function removeUnusedPptxResourceRelationship(context: SlideEditContext, relationshipId: string | undefined) {
  if (!relationshipId || referencedPptxRelationshipIds(context.slideRoot).has(relationshipId)) return;
  const relationship = context.slide.relationships.find(({ id }: { id: string }) => id === relationshipId);
  if (!relationship) return;
  updateOoxmlRelationships(context.entries, context.slide.partPath, { removeIds: [relationshipId] });
  if (relationship.targetMode !== 'Internal') return;
  const retainedReferences = referencedPptxRelationshipIds(context.slideRoot);
  const retainedRelationshipTargetsPart = context.slide.relationships.some((candidate) =>
    candidate.id !== relationshipId
      && retainedReferences.has(candidate.id)
      && candidate.targetMode === 'Internal'
      && candidate.resolvedTarget === relationship.resolvedTarget);
  if (retainedRelationshipTargetsPart
    || !isExclusivelyReferencedBy(context.inspection.packageModel, relationship.resolvedTarget, context.slide.partPath)) return;
  deletePart(context.entries, relationship.resolvedTarget);
  updateOoxmlContentTypes(context.entries, {
    overrides: { [relationship.resolvedTarget]: null }, cleanupOrphans: true, cleanupUnusedDefaults: true,
  });
}

export { removeUnusedPptxResourceRelationship };

function applyPptxReplaceMediaEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, media: MediaInput & { label: string; elementNames: readonly string[]; relationshipKinds: readonly string[] }) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  if (picture.name.localName !== 'pic') throw new TypeError(`PPTX shape is not ${media.label}: ${command.shapeId}`);
  const mediaElement = media.elementNames
    .map((localName: string) => firstDescendant(picture, localName))
    .find(Boolean);
  const relationshipId = relationshipReferences(mediaElement)[0];
  const relationship = context.slide.relationships.find(({ id }: { id: string }) => id === relationshipId);
  const relationshipKind = relationship?.type.slice(relationship.type.lastIndexOf('/') + 1);
  if (!mediaElement || !relationship || !relationshipKind || !media.relationshipKinds.includes(relationshipKind)) {
    throw new Error(`PPTX ${media.label} relationship is missing: ${command.shapeId}`);
  }
  const bytes = media.bytes(command);
  if (!command.mimeType) throw new TypeError('PPTX media MIME type is required');
  const extension = media.formats[command.mimeType];
  if (!extension) throw new TypeError('Unsupported PPTX media MIME type');
  const mediaDirectory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const mediaPart = allocatePart(entries, mediaDirectory, media.stem, `.${extension}`);
  entries.set(mediaPart, bytes);
  updateOoxmlContentTypes(entries, { defaults: { [extension]: command.mimeType } });
  const extensionMedia = powerpoint2010Media(picture);
  const extensionRelationshipId = relationshipReferences(extensionMedia)[0];
  const extensionRelationship = context.slide.relationships.find(({ id }: { id: string }) => id === extensionRelationshipId);
  if (extensionRelationship && (extensionRelationship.targetMode !== relationship.targetMode
    || extensionRelationship.resolvedTarget !== relationship.resolvedTarget)) {
    throw new Error(`PPTX ${media.label} extension relationship does not match its media source: ${command.shapeId}`);
  }
  const selectedReferences = new Map([[mediaElement, relationship.id]]);
  if (extensionRelationship && extensionMedia) selectedReferences.set(extensionMedia, extensionRelationship.id);
  const sharedIds = new Set<string>();
  for (const element of [context.slideRoot, ...allDescendants(context.slideRoot)]) {
    for (const item of element.attributes) {
      if ((item.name.localName === 'id' || item.name.localName === 'embed' || item.name.localName === 'link')
        && item.name.namespaceUri.includes('/relationships') && selectedReferences.get(element) !== item.value) {
        sharedIds.add(item.value);
      }
    }
  }
  const relationshipUpdates: {id:string; type:string; target:string; targetMode:"Internal"}[] = [];
  const replacements = new Map<string,string>();
  const target = relativeTarget(context.slide.partPath, mediaPart);
  for (const [element, oldId] of selectedReferences) {
    let id = replacements.get(oldId);
    if (!id) {
      id = sharedIds.has(oldId)
        ? allocateRelationshipId([...context.slide.relationships, ...relationshipUpdates]) : oldId;
      replacements.set(oldId, id);
      relationshipUpdates.push({
        id, type: oldId === relationship.id
          ? `${context.inspection.profile.documentRelationships}/${media.relationshipKind}` : MEDIA_RELATIONSHIP_TYPE,
        target, targetMode: 'Internal',
      });
    }
    for (const item of [...element.attributes]) {
      if (item.value !== oldId || !item.name.namespaceUri.includes('/relationships')) continue;
      if (element === extensionMedia && item.name.localName === 'link') {
        setOoxmlAttribute(element, item.name, undefined);
        setOoxmlAttribute(element, ooxmlName(item.name.prefix, 'embed', item.name.namespaceUri), id);
      } else if (oldId !== id) setOoxmlAttribute(element, item.name, id);
    }
  }
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: relationshipUpdates });
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  const newTargets = inspectPptxPackage(entries).packageModel.relationshipSets;
  const previousPart = relationship.resolvedTarget.replace(/[?#].*$/u, '');
  if (relationship.targetMode === 'Internal' && !newTargets.some(set => set.relationships.some(item =>
    item.targetMode === 'Internal' && item.resolvedTarget.replace(/[?#].*$/u, '') === previousPart))) {
    deletePart(entries, previousPart);
    updateOoxmlContentTypes(entries, {
      overrides: { [previousPart]: null }, cleanupOrphans: true, cleanupUnusedDefaults: true,
    });
  }
}
