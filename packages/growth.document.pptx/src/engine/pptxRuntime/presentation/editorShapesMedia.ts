// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorShapesMedia.mjs
import * as path from 'node:path';
import { randomUUID } from 'node:crypto';
import { sha256Hex } from '@mokrew/document/metadata/sha256';
import { paintPptxSvg } from './svgPaint.js';
import { setPptxTextWarp } from './textWarp.js';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { groupTopLevelPptxShapes, ungroupTopLevelPptxShape } from './shapeGrouping.js';
import { createPptxTableGraphicFrame } from './tableCreation.js';
import { createPptxChart } from './chartCreation.js';
import { CHART_WORKBOOK_TYPE } from '@mokrew/document/drawing/chart-creation';
import { arrangeTopLevelPptxShapes } from './shapeArrangement.js';
import { validatePptxTransitionEffect } from './transitionValidation.js';
import { relativePptxShapePosition } from './shapeOrder.js';
import { PPTX_MEDIA_TRACK_EXTENSION, PPTX_MEDIA_TRACK_RELATIONSHIP } from './editorConstants.js';
import { SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI, CHART_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, SLIDE_SIZE_TYPES, CATEGORY_VALUE_CHARTS, INSERTABLE_PRESET_SHAPES, INSERTABLE_CONNECTOR_PRESETS, BASIC_ENTRANCE_ANIMATIONS, ANIMATION_TRIGGER_NODE_TYPES, SAFE_PPTX_TEXT_ACTIONS, PPTX_RELATIVE_SHAPE_ACTIONS, SECTION_EXTENSION_URI, MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, percentageNumber, requiredBoolean, xmlToken } from './editorXmlSupport.js';
import { mediaShapeKind, removeAnimationsForShape } from './editorAnimationComments.js';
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
import { PPTX_SVG_EXTENSION_URI, PPTX_SVG_MIME, isPptxSvg, pptxPictureMeasurements } from './pictureResources.js';
export function applyPptxDeleteShapeEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const target = requiredShape(context.slideRoot, command.shapeId);
  const shapeId = shapeIdentity(target);
  const relationshipIds = relationshipReferences(target);
  const parent = findParent(context.slideRoot, target);
  if (!parent) throw new Error(`PPTX shape parent was not found: ${command.shapeId}`);
  removeNode(parent, target);
  detachConnectorEndpoints(context.slideRoot, shapeId);
  removeAnimationsForShape(context.slideRoot, shapeId);
  const remainingReferences = new Set(relationshipReferences(context.slideRoot));
  const removableRelationships = relationshipIds
    .filter((id) => !remainingReferences.has(id))
    .map((id) => context.slide.relationships.find((relationship) => relationship.id === id))
    .filter((relationship) => relationship && ownedShapeRelationship(relationship));
  if (removableRelationships.length > 0) {
    updateOoxmlRelationships(entries, context.slide.partPath, { removeIds: removableRelationships.map(({ id }) => id) });
    for (const relationship of removableRelationships) {
      if (relationship.targetMode !== 'Internal'
        || !isExclusivelyReferencedBy(context.inspection.packageModel, relationship.resolvedTarget, context.slide.partPath)) continue;
      deletePart(entries, relationship.resolvedTarget);
      updateOoxmlContentTypes(entries, {
        overrides: { [relationship.resolvedTarget]: null }, cleanupOrphans: true, cleanupUnusedDefaults: true,
      });
    }
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxConnectorConnectionsEdit(entries, command) {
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

function validatedConnectorConnection(slideRoot, connectorId, value, field) {
  if (value === null) return null;
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new TypeError(`PPTX ${field} must be a connection object or null`);
  }
  const targetShapeId = validatedId(value.shapeId, `${field}.shapeId`);
  if (targetShapeId === connectorId) throw new TypeError(`PPTX ${field} cannot target its own connector shape`);
  requiredShape(slideRoot, targetShapeId);
  return Object.freeze({ shapeId: targetShapeId, index: nonnegativeInteger(value.index, `${field}.index`) });
}

function connectorConnectionElement(localName, connection, profile) {
  return ooxmlElement(ooxmlName('a', localName, profile.drawingml), [
    { name: ooxmlName('', 'id', ''), value: connection.shapeId },
    { name: ooxmlName('', 'idx', ''), value: String(connection.index) },
  ]);
}

export function applyPptxShapeStructureEdit(entries, command) {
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
    if (!Array.isArray(command.shapeIds) || command.shapeIds.length < 2) throw new TypeError('PPTX grouping requires at least two shape identities');
    const selection = command.shapeIds.map(id => requiredShape(context.slideRoot, id));
    const parent = findParent(context.slideRoot, selection[0]);
    if (!['spTree', 'grpSp'].includes(parent?.name?.localName) || selection.some(shape => !parent.children.includes(shape))) {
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
    const target = requiredShape(context.slideRoot, command.shapeId);
    const parent = findParent(context.slideRoot, target);
    if (!parent || !['spTree', 'grpSp'].includes(parent.name?.localName)) {
      throw new Error(`PPTX shape has no reorderable drawing parent: ${command.shapeId}`);
    }
    const siblings = topLevelShapeNodes(parent);
    const current = siblings.indexOf(target);
    const position = command.relativeToShapeId === undefined ? nonnegativeInteger(command.position, 'position')
      : relativePptxShapePosition(current, siblings.indexOf(requiredShape(context.slideRoot, command.relativeToShapeId)), command.placement);
    if (position >= siblings.length) throw new RangeError(`PPTX shape z-order position must be between 0 and ${siblings.length - 1}: ${position}`);
    if (current !== position) {
      removeNode(parent, target);
      const remaining = topLevelShapeNodes(parent);
      const successor = remaining[position];
      if (successor) parent.children.splice(parent.children.indexOf(successor), 0, target);
      else {
        const predecessor = remaining.at(-1);
        parent.children.splice(predecessor ? parent.children.indexOf(predecessor) + 1 : parent.children.length, 0, target);
      }
    }
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  if (command.kind === 'presentation.ungroupShape') {
    const group = requiredShape(context.slideRoot, command.shapeId);
    const parent = findParent(context.slideRoot, group);
    if (!['spTree', 'grpSp'].includes(parent?.name?.localName)) throw new Error('PPTX group has no drawing parent');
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

function topLevelShapeNodes(shapeTree) {
  return elementChildren(shapeTree).filter(({ name }) => ['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'].includes(name.localName));
}

function remapDuplicatedShapeIdentities(slideRoot, duplicate) {
  const used = new Set(allShapeNodes(slideRoot).map(shapeIdentity));
  const identities = descendants(duplicate, 'cNvPr');
  const remapped = new Map();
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
    if (remapped.has(previous)) setOoxmlAttribute(connection, ooxmlName('', 'id', ''), remapped.get(previous));
  }
}

function detachConnectorEndpoints(slideRoot, deletedShapeId) {
  const endpoints = allDescendants(slideRoot).filter((node) => (
    ['stCxn', 'endCxn'].includes(node.name.localName)
    && attribute(node, 'id') === deletedShapeId
  ));
  for (const endpoint of endpoints) {
    const parent = findParent(slideRoot, endpoint);
    if (!parent) throw new Error(`PPTX connector endpoint parent was not found for shape: ${deletedShapeId}`);
    removeNode(parent, endpoint);
  }
}

function translateDuplicatedShape(shape, offsetX, offsetY) {
  if (offsetX === 0 && offsetY === 0) return;
  const transform = firstDescendant(shape, 'xfrm');
  const offset = firstChild(transform, 'off');
  if (!offset) throw new Error('PPTX duplicated shape requires an explicit transform when an offset is requested');
  const x = safeInteger(Number(attribute(offset, 'x') ?? 0), 'shape x');
  const y = safeInteger(Number(attribute(offset, 'y') ?? 0), 'shape y');
  setOoxmlAttribute(offset, ooxmlName('', 'x', ''), String(x + offsetX));
  setOoxmlAttribute(offset, ooxmlName('', 'y', ''), String(y + offsetY));
}

function drawingNamespaces(profile) {
  return [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: profile.presentationml },
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
  ];
}

export function applyPptxAddTextShapeEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const bounds = validateBounds(command.bounds);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const profile = context.inspection.profile;
  const shapeId = command.shapeId === undefined ? allocateShapeId(context.slideRoot) : validatedId(command.shapeId, 'shapeId');
  if (allShapeNodes(context.slideRoot).some((shape) => shapeIdentity(shape) === shapeId)) throw new Error(`PPTX shape Id already exists: ${shapeId}`);
  const p = profile.presentationml;
  const a = profile.drawingml;
  const body = createTextBody(validateParagraphs(command.paragraphs ?? [{ runs: [{ text: command.text ?? '' }] }]), profile);
  if (command.textWarp !== undefined) {
    const layout = firstChild(body, 'bodyPr');
    for (const [name, value] of [['fromWordArt', '1'], ['wrap', 'none'], ['lIns', '0'], ['rIns', '0'], ['tIns', '0'], ['bIns', '0']]) {
      setOoxmlAttribute(layout, ooxmlName('', name, ''), value);
    }
    setPptxTextWarp(layout, command.textWarp, profile);
  }
  const shape = ooxmlElement(ooxmlName('p', 'sp', p), drawingNamespaces(profile), [
    ooxmlElement(ooxmlName('p', 'nvSpPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: shapeId },
        { name: ooxmlName('', 'name', ''), value: command.name ?? `TextBox ${shapeId}` },
      ]),
      ooxmlElement(ooxmlName('p', 'cNvSpPr', p), [{ name: ooxmlName('', 'txBox', ''), value: '1' }]),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    ooxmlElement(ooxmlName('p', 'spPr', p), [], [
      transformElement(bounds, profile),
      ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: ooxmlName('', 'prst', ''), value: 'rect' }], [
        ooxmlElement(ooxmlName('a', 'avLst', a)),
      ]),
      ooxmlElement(ooxmlName('a', 'noFill', a)),
    ]),
    body,
  ]);
  insertBeforeNamedChildren(shapeTree, shape, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxAddShapeEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const bounds = validateBounds(command.bounds);
  const preset = nonemptyString(command.preset, 'preset');
  if (!INSERTABLE_PRESET_SHAPES.has(preset)) throw new TypeError(`PPTX insertable preset shape is unsupported: ${preset}`);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const profile = context.inspection.profile;
  const shapeId = command.shapeId === undefined ? allocateShapeId(context.slideRoot) : validatedId(command.shapeId, 'shapeId');
  if (allShapeNodes(context.slideRoot).some((shape) => shapeIdentity(shape) === shapeId)) throw new Error(`PPTX shape Id already exists: ${shapeId}`);
  const p = profile.presentationml;
  const a = profile.drawingml;
  const shapeProperties = ooxmlElement(ooxmlName('p', 'spPr', p), [], [
    transformElement(bounds, profile),
    ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: ooxmlName('', 'prst', ''), value: preset }], [
      ooxmlElement(ooxmlName('a', 'avLst', a)),
    ]),
  ]);
  setSolidFill(shapeProperties, command.fill ?? { color: '#4472C4' }, profile);
  if (command.line !== undefined) setLine(shapeProperties, command.line, profile);
  const shape = ooxmlElement(ooxmlName('p', 'sp', p), drawingNamespaces(profile), [
    ooxmlElement(ooxmlName('p', 'nvSpPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: shapeId },
        { name: ooxmlName('', 'name', ''), value: command.name ?? `${preset} ${shapeId}` },
      ]),
      ooxmlElement(ooxmlName('p', 'cNvSpPr', p)),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    shapeProperties,
    createTextBody([{ runs: [{ text: command.text ?? '' }] }], profile),
  ]);
  insertBeforeNamedChildren(shapeTree, shape, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxAddConnectorEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const bounds = validateBounds(command.bounds);
  const preset = nonemptyString(command.preset, 'preset');
  if (!INSERTABLE_CONNECTOR_PRESETS.has(preset)) throw new TypeError(`PPTX connector preset is unsupported: ${preset}`);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const profile = context.inspection.profile;
  const shapeId = command.shapeId === undefined ? allocateShapeId(context.slideRoot) : validatedId(command.shapeId, 'shapeId');
  if (allShapeNodes(context.slideRoot).some((shape) => shapeIdentity(shape) === shapeId)) throw new Error(`PPTX shape Id already exists: ${shapeId}`);
  const start = validatedConnectorConnection(context.slideRoot, shapeId, command.startConnection ?? null, 'startConnection');
  const end = validatedConnectorConnection(context.slideRoot, shapeId, command.endConnection ?? null, 'endConnection');
  const p = profile.presentationml;
  const a = profile.drawingml;
  const connectionProperties = ooxmlElement(ooxmlName('p', 'cNvCxnSpPr', p), [], [
    ...(start ? [connectorConnectionElement('stCxn', start, profile)] : []),
    ...(end ? [connectorConnectionElement('endCxn', end, profile)] : []),
  ]);
  const transform = transformElement(bounds, profile);
  for (const [field, name] of [['flipHorizontal', 'flipH'], ['flipVertical', 'flipV']]) {
    if (command[field] !== undefined && requiredBoolean(command[field], field)) {
      setOoxmlAttribute(transform, ooxmlName('', name, ''), '1');
    }
  }
  const shapeProperties = ooxmlElement(ooxmlName('p', 'spPr', p), [], [
    transform,
    ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: ooxmlName('', 'prst', ''), value: preset }], [
      ooxmlElement(ooxmlName('a', 'avLst', a)),
    ]),
  ]);
  setLine(shapeProperties, command.line ?? { color: '#203864', width: 1.5 }, profile);
  insertBeforeNamedChildren(shapeTree, ooxmlElement(ooxmlName('p', 'cxnSp', p), drawingNamespaces(profile), [
    ooxmlElement(ooxmlName('p', 'nvCxnSpPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: shapeId },
        { name: ooxmlName('', 'name', ''), value: command.name ?? `Connector ${shapeId}` },
      ]),
      connectionProperties,
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    shapeProperties,
  ]), ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxAddTableEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const bounds = validateBounds(command.bounds);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const shapeId = command.shapeId === undefined ? allocateShapeId(context.slideRoot) : validatedId(command.shapeId, 'shapeId');
  if (allShapeNodes(context.slideRoot).some((shape) => shapeIdentity(shape) === shapeId)) throw new Error(`PPTX shape Id already exists: ${shapeId}`);
  const table = createPptxTableGraphicFrame({
    profile: context.inspection.profile,
    shapeId,
    name: command.name === undefined ? `Table ${shapeId}` : nonemptyString(command.name, 'name'),
    bounds,
    rows: command.rows,
    columns: command.columns,
    cells: command.cells,
  });
  const extensionIndex = shapeTree.children.findIndex((child) => child.kind === 'element' && child.name.localName === 'extLst');
  if (extensionIndex < 0) shapeTree.children.push(table);
  else shapeTree.children.splice(extensionIndex, 0, table);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxAddChartEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const bounds = validateBounds(command.bounds);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const shapeId = command.shapeId === undefined ? allocateShapeId(context.slideRoot) : validatedId(command.shapeId, 'shapeId');
  if (allShapeNodes(context.slideRoot).some((shape) => shapeIdentity(shape) === shapeId)) throw new Error(`PPTX shape Id already exists: ${shapeId}`);
  const chartPart = allocatePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'charts'), 'chart', '.xml');
  const workbookPart = allocatePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'embeddings'), 'mokrew-chart-', '.xlsx');
  const relationshipId = allocateRelationshipId(context.slide.relationships);
  const workbookRelationshipId = 'rId1';
  const created = createPptxChart({
    profile: context.inspection.profile,
    shapeId,
    name: command.name === undefined ? `Chart ${shapeId}` : nonemptyString(command.name, 'name'),
    bounds,
    relationshipId,
    workbookRelationshipId,
    chartType: command.chartType,
    title: command.title ?? '',
    series: command.series,
  });
  writeArchiveText(entries, chartPart, created.chartXml);
  entries.set(workbookPart, created.workbook);
  updateOoxmlContentTypes(entries, { overrides: { [chartPart]: CHART_CONTENT_TYPE, [workbookPart]: CHART_WORKBOOK_TYPE } });
  updateOoxmlRelationships(entries, chartPart, { upsert: [{
    id: workbookRelationshipId,
    type: `${context.inspection.profile.documentRelationships}/package`,
    target: relativeTarget(chartPart, workbookPart),
    targetMode: 'Internal',
  }] });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: relationshipId,
    type: `${context.inspection.profile.documentRelationships}/chart`,
    target: relativeTarget(context.slide.partPath, chartPart),
    targetMode: 'Internal',
  }] });
  const extensionIndex = shapeTree.children.findIndex((child) => child.kind === 'element' && child.name.localName === 'extLst');
  if (extensionIndex < 0) shapeTree.children.push(created.frame);
  else shapeTree.children.splice(extensionIndex, 0, created.frame);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return [context.slide.partPath, relationshipPart(context.slide.partPath), '[Content_Types].xml',
    chartPart, relationshipPart(chartPart), workbookPart];
}

export function applyPptxAddImageEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const slot = validateBounds(command.bounds);
  const image = pictureInput(command);
  const bounds = command.fitImage === true ? fitPicture(slot, image.dimensions) : slot;
  const shapeId = command.shapeId === undefined ? allocateShapeId(context.slideRoot) : validatedId(command.shapeId, 'shapeId');
  if (allShapeNodes(context.slideRoot).some((shape) => shapeIdentity(shape) === shapeId)) throw new Error(`PPTX shape Id already exists: ${shapeId}`);
  const profile = context.inspection.profile;
  const p = profile.presentationml;
  const a = profile.drawingml;
  const blip = ooxmlElement(ooxmlName('a', 'blip', a));
  writePictureSources(entries, context, blip, image);
  const picture = ooxmlElement(ooxmlName('p', 'pic', p), [
    ...drawingNamespaces(profile), { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
  ], [
    ooxmlElement(ooxmlName('p', 'nvPicPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: shapeId },
        { name: ooxmlName('', 'name', ''), value: nonemptyString(command.name, 'name') },
        ...(command.alt ? [{ name: ooxmlName('', 'descr', ''), value: string(command.alt, 'alt') }] : []),
      ]),
      ooxmlElement(ooxmlName('p', 'cNvPicPr', p)),
      ooxmlElement(ooxmlName('p', 'nvPr', p)),
    ]),
    ooxmlElement(ooxmlName('p', 'blipFill', p), [], [
      blip,
      ooxmlElement(ooxmlName('a', 'stretch', a), [], [ooxmlElement(ooxmlName('a', 'fillRect', a))]),
    ]),
    ooxmlElement(ooxmlName('p', 'spPr', p), [], [
      transformElement(bounds, profile),
      ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: ooxmlName('', 'prst', ''), value: 'rect' }], [ooxmlElement(ooxmlName('a', 'avLst', a))]),
    ]),
  ]);
  insertBeforeNamedChildren(shapeTree, picture, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return shapeId;
}

function pictureInput(command) {
  const bytes = imageBytes(command);
  const raster = pptxPictureMeasurements(bytes, command.mimeType);
  if (!raster) throw new Error('PPTX picture data does not match a supported image');
  if (command.svgBase64 === undefined) return { bytes, mimeType: command.mimeType, dimensions: raster };
  if (command.mimeType !== 'image/png' || typeof command.svgBase64 !== 'string' || command.svgBase64.length > 16 * 1024 * 1024
    || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/u.test(command.svgBase64)) {
    throw new TypeError('A PPTX SVG graphic requires valid SVG bytes and a PNG fallback');
  }
  const svg = Buffer.from(command.svgBase64, 'base64');
  if (!isPptxSvg(svg)) throw new TypeError('PPTX graphic is not a valid SVG');
  return { bytes, svg, mimeType: command.mimeType, dimensions: pptxPictureMeasurements(svg, PPTX_SVG_MIME) ?? raster };
}

function writePictureSources(entries, context, blip, image, existingSvg) {
  const profile = context.inspection.profile;
  const directory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const relationships = [...context.slide.relationships];
  const additions = [];
  const store = (bytes, mimeType, extension) => {
    const part = allocatePart(entries, directory, 'image', `.${extension}`);
    entries.set(part, bytes);
    const defaultType = ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, part);
    if (defaultType !== mimeType) updateOoxmlContentTypes(entries, defaultType
      ? { overrides: { [part]: mimeType } } : { defaults: { [extension]: mimeType } });
    const id = allocateRelationshipId(relationships);
    const relationship = { id, type: `${profile.documentRelationships}/image`,
      target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal' };
    relationships.push(relationship);
    additions.push(relationship);
    return id;
  };
  const fallbackId = store(image.bytes, image.mimeType, IMAGE_FORMATS[image.mimeType]);
  setOoxmlAttribute(blip, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
  setOoxmlAttribute(blip, ooxmlName('r', 'embed', profile.relationshipAttributes), fallbackId);
  if (!existingSvg) setOoxmlAttribute(blip, ooxmlName('r', 'link', profile.relationshipAttributes), undefined);
  if (image.svg) {
    const svgId = store(image.svg, PPTX_SVG_MIME, 'svg');
    if (existingSvg) {
      setOoxmlAttribute(existingSvg, ooxmlName('r', 'embed', profile.relationshipAttributes), svgId);
      updateOoxmlRelationships(entries, context.slide.partPath, { upsert: additions });
      return;
    }
    const extensions = firstChildInNamespace(blip, 'extLst', profile.drawingml)
      ?? ensureChild(blip, 'extLst', 'a', profile.drawingml);
    extensions.children.push(ooxmlElement(ooxmlName('a', 'ext', profile.drawingml), [
      { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: profile.drawingml },
      { name: ooxmlName('', 'uri', ''), value: PPTX_SVG_EXTENSION_URI },
    ], [ooxmlElement(ooxmlName('asvg', 'svgBlip', OOXML_NAMESPACE.drawingSvg), [
      { name: ooxmlName('xmlns', 'asvg', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.drawingSvg },
      { name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: svgId },
    ])]));
  }
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: additions });
}

function fitPicture(slot, dimensions) {
  const scale = Math.min(slot.width / dimensions.width, slot.height / dimensions.height);
  const width = Math.max(1, Math.round(dimensions.width * scale));
  const height = Math.max(1, Math.round(dimensions.height * scale));
  return { x: slot.x + Math.round((slot.width - width) / 2), y: slot.y + Math.round((slot.height - height) / 2), width, height };
}

export function applyPptxAddVideoEdit(entries, command) {
  applyPptxAddMediaEdit(entries, command, {
    formats: VIDEO_FORMATS, bytes: videoBytes, relationshipKind: 'video', mediaElement: 'videoFile', stem: 'video',
  });
}

export function applyPptxAddAudioEdit(entries, command) {
  applyPptxAddMediaEdit(entries, command, {
    formats: AUDIO_FORMATS, bytes: audioBytes, relationshipKind: 'audio', mediaElement: 'audioFile', stem: 'audio',
  });
}

function applyPptxAddMediaEdit(entries, command, media) {
  const context = slideEditContext(entries, command.slideId);
  const shapeTree = firstDescendant(context.slideRoot, 'spTree');
  if (!shapeTree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const bounds = validateBounds(command.bounds);
  const bytes = media.bytes(command);
  const extension = media.formats[command.mimeType];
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
  const shapeId = command.shapeId === undefined ? allocateShapeId(context.slideRoot) : validatedId(command.shapeId, 'shapeId');
  if (allShapeNodes(context.slideRoot).some((shape) => shapeIdentity(shape) === shapeId)) throw new Error(`PPTX shape Id already exists: ${shapeId}`);
  const profile = context.inspection.profile;
  const p = profile.presentationml;
  const a = profile.drawingml;
  const picture = ooxmlElement(ooxmlName('p', 'pic', p), [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: p },
    { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: a },
    { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
  ], [
    ooxmlElement(ooxmlName('p', 'nvPicPr', p), [], [
      ooxmlElement(ooxmlName('p', 'cNvPr', p), [
        { name: ooxmlName('', 'id', ''), value: shapeId },
        { name: ooxmlName('', 'name', ''), value: nonemptyString(command.name, 'name') },
        ...(command.alt ? [{ name: ooxmlName('', 'descr', ''), value: string(command.alt, 'alt') }] : []),
      ]),
      ooxmlElement(ooxmlName('p', 'cNvPicPr', p), [], [
        ooxmlElement(ooxmlName('a', 'picLocks', a), [{ name: ooxmlName('', 'noChangeAspect', ''), value: '1' }]),
      ]),
      ooxmlElement(ooxmlName('p', 'nvPr', p), [], [
        ooxmlElement(ooxmlName('a', media.mediaElement, a), [
          { name: ooxmlName('r', 'link', profile.relationshipAttributes), value: relationshipId },
        ]),
      ]),
    ]),
    ooxmlElement(ooxmlName('p', 'blipFill', p), [], [
      ooxmlElement(ooxmlName('a', 'blip', a)),
      ooxmlElement(ooxmlName('a', 'stretch', a), [], [ooxmlElement(ooxmlName('a', 'fillRect', a))]),
    ]),
    ooxmlElement(ooxmlName('p', 'spPr', p), [], [
      transformElement(bounds, profile),
      ooxmlElement(ooxmlName('a', 'prstGeom', a), [{ name: ooxmlName('', 'prst', ''), value: 'rect' }], [ooxmlElement(ooxmlName('a', 'avLst', a))]),
    ]),
  ]);
  shapeTree.children.push(picture);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxReplaceImageEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  const blip = pictureBlip(context, picture);
  if (command.sourceResource !== undefined || command.sourceHash !== undefined) {
    assertShapeUnlocked(picture, 'noSelect', 'picture processing');
    assertShapeUnlocked(picture, 'noCrop', 'picture processing');
    const id = relationshipAttributeValue(blip, 'embed');
    const source = context.slide.relationships.find(item => item.id === id && item.targetMode === 'Internal' && item.type.endsWith('/image'));
    const data = source && entries.get(source.resolvedTarget);
    if (!data || source.resolvedTarget !== command.sourceResource || sha256Hex(data) !== command.sourceHash
      || relationshipAttributeValue(blip,'link') || firstDescendant(blip,'svgBlip') || firstDescendant(blip,'imgProps')) {
      throw new Error('PPTX picture source changed or has unsupported alternate data');
    }
  }
  const image = pictureInput(command);
  const oldIds = [relationshipAttributeValue(blip, 'embed'), relationshipAttributeValue(blip, 'link')];
  const extensions = firstChild(blip, 'extLst');
  for (const extension of elementChildren(extensions, 'ext')) {
    const staleSources = elementChildren(extension).filter(node =>
      node.name.localName === 'svgBlip' && node.name.namespaceUri === OOXML_NAMESPACE.drawingSvg
      || node.name.localName === 'imgProps' && node.name.namespaceUri === OOXML_NAMESPACE.drawing2010);
    for (const source of staleSources) {
      oldIds.push(...relationshipReferences(source));
      removeNode(extension, source);
    }
    if (staleSources.length && !elementChildren(extension).length) removeNode(extensions, extension);
  }
  writePictureSources(entries, context, blip, image);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  retirePictureResources(context, oldIds);
  return shapeIdentity(picture);
}

function prepareSvgPaint(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  const blip = pictureBlip(context, picture);
  assertShapeUnlocked(picture, 'noSelect', 'graphic paint');
  const drawing = context.inspection.profile.drawingml;
  const extensions = firstChildInNamespace(blip, 'extLst', drawing);
  const extension = elementChildrenInNamespace(extensions, 'ext', drawing)
    .find(item => attribute(item, 'uri')?.replace(/[{}]/gu, '').toUpperCase() === PPTX_SVG_EXTENSION_URI.slice(1, -1));
  const svg = firstChildInNamespace(extension, 'svgBlip', OOXML_NAMESPACE.drawingSvg);
  const svgId = relationshipAttributeValue(svg, 'embed');
  const relation = context.slide.relationships.find(item => item.id === svgId && item.targetMode === 'Internal' && item.type.endsWith('/image'));
  if (!relation || relation.resolvedTarget !== command.resourceId) throw new Error('PPTX graphic must reference the current embedded SVG');
  const original = entries.get(relation.resolvedTarget);
  if (!original) throw new Error('PPTX graphic SVG bytes are missing');
  const bytes = paintPptxSvg(original, command);
  return { context, picture, blip, svg, svgId, original, bytes, hash: sha256Hex(bytes) };
}

export function previewPptxSvgPaint(entries, command) {
  const { bytes, hash } = prepareSvgPaint(entries, command);
  return { svgBase64: bytes.toString('base64'), hash };
}

export function applyPptxSvgPaintEdit(entries, command) {
  const { context, picture, blip, svg, svgId, original, bytes, hash } = prepareSvgPaint(entries, command);
  if (hash !== command.paintedHash) throw new Error('PPTX fallback does not match the prepared SVG paint');
  if (Buffer.from(original).equals(bytes)) return shapeIdentity(picture);
  if (command.mimeType !== 'image/png') throw new TypeError('PPTX SVG paint requires a PNG fallback');
  const image = pictureInput({ mimeType: command.mimeType, dataBase64: command.dataBase64, svgBase64: bytes.toString('base64') });
  const raster = pptxPictureMeasurements(image.bytes, 'image/png');
  if (raster.width > 2048 || raster.height > 2048) throw new RangeError('PPTX SVG compatibility image exceeds the supported size');
  const { width, height } = image.dimensions;
  const scale = Math.min(raster.width / width, raster.height / height);
  if (Math.abs(raster.width - width * scale) > 2 || Math.abs(raster.height - height * scale) > 2) {
    throw new RangeError('PPTX SVG compatibility image does not match the vector aspect ratio');
  }
  const fallbackId = relationshipAttributeValue(blip, 'embed');
  writePictureSources(entries, context, blip, image, svg);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  retirePictureResources(context, [fallbackId, svgId]);
  return shapeIdentity(picture);
}

function pictureBlip(context, picture) {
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

function retirePictureResources(context, ids) {
  const references = referencedPptxRelationshipIds(context.slideRoot);
  const removed = context.slide.relationships.filter(item => ids.includes(item.id) && !references.has(item.id)
    && item.type.endsWith('/image'));
  if (!removed.length) return;
  const removedIds = new Set(removed.map(({ id }) => id));
  updateOoxmlRelationships(context.entries, context.slide.partPath, { removeIds: [...removedIds] });
  const retained = context.inspection.packageModel.relationshipSets.flatMap(({ sourcePart, relationships }) => relationships
    .filter(item => item.targetMode === 'Internal' && (sourcePart !== context.slide.partPath || !removedIds.has(item.id)))
    .map(({ resolvedTarget }) => resolvedTarget));
  const unused = new Set(removed.filter(item => item.targetMode === 'Internal' && !retained.includes(item.resolvedTarget))
    .map(({ resolvedTarget }) => resolvedTarget));
  for (const part of unused) deletePart(context.entries, part);
  if (unused.size) updateOoxmlContentTypes(context.entries, {
    overrides: Object.fromEntries([...unused].map(part => [part, null])), cleanupOrphans: true, cleanupUnusedDefaults: true,
  });
}

export function applyPptxImageTransparencyEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  const blip = pictureBlip(context, picture);
  const opacity = Math.round((100 - percentageNumber(command.transparency, 'image transparency')) * 1000);
  const drawing = context.inspection.profile.drawingml;
  const existing = elementChildrenInNamespace(blip, 'alphaModFix', drawing);
  if (existing.length === 1 && attribute(existing[0], 'amt') === String(opacity)
    || existing.length === 0 && opacity === 100_000) return shapeIdentity(picture);
  const index = existing.length ? blip.children.indexOf(existing[0]) : -1;
  for (const node of existing) removeNode(blip, node);
  if (opacity !== 100_000) {
    const effect = ooxmlElement(ooxmlName('a', 'alphaModFix', drawing), [
      { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: drawing },
      { name: ooxmlName('', 'amt', ''), value: String(opacity) },
    ]);
    if (index >= 0) blip.children.splice(index, 0, effect);
    else insertBeforeNamedChildren(blip, effect, ['extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return shapeIdentity(picture);
}

export function applyPptxImageAppearanceEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  const blip = pictureBlip(context, picture);
  const drawing = context.inspection.profile.drawingml;
  const effect = (name, attrs = {}, children = []) => ooxmlElement(ooxmlName('a', name, drawing),
    Object.entries(attrs).map(([key, value]) => ({ name: ooxmlName('', key, ''), value: String(value) })), children);
  const namespace = node => setOoxmlAttribute(node, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), drawing);
  const percent = (value, label) => {
    if (!Number.isFinite(value) || value < -100 || value > 100) throw new RangeError(`PPTX ${label} must be between -100 and 100`);
    return Math.round(value * 1000);
  };
  if (command.kind === 'presentation.setImageLuminance') {
    const changes = Object.entries({ bright: command.brightness, contrast: command.contrast })
      .filter(([, value]) => value !== undefined).map(([key, value]) => [key, percent(value, key)]);
    if (!changes.length) throw new TypeError('PPTX picture brightness or contrast is required');
    let luminance = elementChildrenInNamespace(blip, 'lum', drawing).at(-1);
    if (!luminance && changes.some(([, value]) => value !== 0)) {
      luminance = effect('lum');
      namespace(luminance);
      insertBeforeNamedChildren(blip, luminance, ['extLst']);
    }
    if (!luminance) return shapeIdentity(picture);
    for (const [key, value] of changes) setOoxmlAttribute(luminance, ooxmlName('', key, ''), value ? String(value) : undefined);
    if (luminance.attributes.every(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns) && !elementChildren(luminance).length) {
      removeNode(blip, luminance);
    }
  } else {
    const transparent = elementChildrenInNamespace(blip, 'clrChange', drawing).findLast(node =>
      !['0', 'false', 'off'].includes(attribute(node, 'useA'))
      && /^0+(?:\.0+)?%?$/u.test(attribute(firstDescendant(firstChild(node, 'clrTo'), 'alpha'), 'val') ?? ''));
    if (command.color === null) {
      if (!transparent) return shapeIdentity(picture);
      removeNode(blip, transparent);
    } else {
      const color = validateColor(command.color).slice(1);
      const opacity = Math.round(percentageNumber(command.sourceOpacity ?? 100, 'source color opacity') * 1000);
      const sourceColor = effect('srgbClr', { val: color }, opacity === 100_000 ? [] : [effect('alpha', { val: opacity })]);
      const transparentColor = effect('srgbClr', { val: color }, [effect('alpha', { val: 0 })]);
      const next = effect('clrChange', { useA: 1 }, [effect('clrFrom', {}, [sourceColor]), effect('clrTo', {}, [transparentColor])]);
      namespace(next);
      if (transparent) blip.children.splice(blip.children.indexOf(transparent), 1, next);
      else blip.children.unshift(next);
    }
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return shapeIdentity(picture);
}

export function applyPptxReplaceVideoEdit(entries, command) {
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

export function applyPptxReplaceAudioEdit(entries, command) {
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

export function applyPptxMediaPosterEdit(entries, command) {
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
  if (!command.poster || typeof command.poster !== 'object' || Array.isArray(command.poster)) {
    throw new TypeError('PPTX media poster must be an image object or null');
  }
  const bytes = imageBytes(command.poster);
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

export function applyPptxAddMediaCaptionEdit(entries, command) {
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
  const ns = OOXML_NAMESPACE.powerpoint2017MediaTracks;
  const extList = ensureChild(media, 'extLst', 'p14', OOXML_NAMESPACE.powerpoint2010);
  const ext = elementChildrenInNamespace(extList, 'ext', profile.presentationml)
    .find(node => attribute(node, 'uri') === PPTX_MEDIA_TRACK_EXTENSION)
    ?? appendElement(extList, ooxmlElement(ooxmlName('p', 'ext', profile.presentationml), [
      { name: ooxmlName('', 'uri', ''), value: PPTX_MEDIA_TRACK_EXTENSION },
    ]));
  const tracks = firstChildInNamespace(ext, 'tracksInfo', ns)
    ?? appendElement(ext, ooxmlElement(ooxmlName('p173', 'tracksInfo', ns), [
      { name: ooxmlName('xmlns', 'p173', OOXML_NAMESPACE.xmlns), value: ns },
      { name: ooxmlName('', 'displayLoc', ''), value: 'media' },
    ]));
  const list = firstChildInNamespace(tracks, 'trackLst', ns)
    ?? appendElement(tracks, ooxmlElement(ooxmlName('p173', 'trackLst', ns)));
  const part = allocatePart(entries, path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media'), 'caption', '.vtt');
  const relationships = pptxRelationshipsFor(inspectPptxPackage(entries).packageModel, context.slide.partPath);
  const id = allocateRelationshipId(relationships);
  list.children.push(ooxmlElement(ooxmlName('p173', 'track', ns), [
    { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: profile.relationshipAttributes },
    { name: ooxmlName('', 'id', ''), value: '{' + randomUUID().toUpperCase() + '}' },
    { name: ooxmlName('', 'label', ''), value: label },
    ...(language ? [{ name: ooxmlName('', 'lang', ''), value: language }] : []),
    { name: ooxmlName('r', 'embed', profile.relationshipAttributes), value: id },
  ]));
  entries.set(part, bytes);
  updateOoxmlContentTypes(entries, { overrides: { [part]: 'text/vtt' } });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id, type: PPTX_MEDIA_TRACK_RELATIONSHIP, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal',
  }] });
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return shapeIdentity(picture);
}

function appendElement(parent, child) {
  parent.children.push(child);
  return child;
}

export function applyPptxMediaTrimEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  mediaShapeKind(context, picture);
  let media = powerpoint2010Media(picture);
  if (command.trim === null) {
    const trim = firstChild(media, 'trim');
    if (trim) removeNode(media, trim);
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  if (!command.trim || typeof command.trim !== 'object' || Array.isArray(command.trim)) {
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

export function applyPptxMediaBookmarksEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  mediaShapeKind(context, picture);
  if (!Array.isArray(command.bookmarks)) throw new TypeError('PPTX media bookmarks must be an array');
  if (command.bookmarks.length > 1_000) throw new RangeError('PPTX media cannot have more than 1,000 bookmarks');
  const bookmarks = command.bookmarks.map((bookmark, index) => {
    if (!bookmark || typeof bookmark !== 'object' || Array.isArray(bookmark)) {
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

function assertReferencedMediaBookmarksRemain(slideRoot, mediaShapeId, bookmarks) {
  const retainedNames = new Set(bookmarks.map(({ name }) => name));
  const timing = firstChild(slideRoot, 'timing');
  const referencedNames = allDescendants(timing).flatMap((candidate) => (
    candidate.name.localName === 'bmkTgt'
      && candidate.name.namespaceUri === OOXML_NAMESPACE.powerpoint2010
      && attribute(candidate, 'spid') === mediaShapeId
      ? [attribute(candidate, 'bmkName')]
      : []
  ));
  const missingName = referencedNames.find((name) => !retainedNames.has(name));
  if (missingName !== undefined) {
    throw new Error(`PPTX media bookmark is still referenced by an animation: ${missingName}`);
  }
}

function createPowerpoint2010Media(context, picture) {
  const sourceElement = ['audioFile', 'videoFile', 'quickTimeFile']
    .map((localName) => firstDescendant(picture, localName))
    .find(Boolean);
  const sourceRelationshipId = relationshipReferences(sourceElement)[0];
  const sourceRelationship = context.slide.relationships.find(({ id }) => id === sourceRelationshipId);
  if (!sourceRelationship) throw new Error(`PPTX media source relationship is missing: ${shapeIdentity(picture)}`);
  const relationshipId = allocateRelationshipId(context.slide.relationships);
  updateOoxmlRelationships(context.entries, context.slide.partPath, { upsert: [{
    id: relationshipId,
    type: MEDIA_RELATIONSHIP_TYPE,
    target: sourceRelationship.target,
    targetMode: sourceRelationship.targetMode,
  }] });
  setOoxmlAttribute(context.slideRoot, ooxmlName('xmlns', 'p14', OOXML_NAMESPACE.xmlns), OOXML_NAMESPACE.powerpoint2010);
  const nonVisualProperties = firstChild(firstChild(picture, 'nvPicPr'), 'nvPr');
  if (!nonVisualProperties) throw new Error(`PPTX media shape has no non-visual properties: ${shapeIdentity(picture)}`);
  const extensionList = ensureChild(nonVisualProperties, 'extLst', 'p', context.inspection.profile.presentationml);
  const media = ooxmlElement(ooxmlName('p14', 'media', OOXML_NAMESPACE.powerpoint2010), [
    { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: context.inspection.profile.relationshipAttributes },
    {
      name: ooxmlName('r', sourceRelationship.targetMode === 'External' ? 'link' : 'embed', context.inspection.profile.relationshipAttributes),
      value: relationshipId,
    },
  ]);
  extensionList.children.push(ooxmlElement(ooxmlName('p', 'ext', context.inspection.profile.presentationml), [
    { name: ooxmlName('', 'uri', ''), value: MEDIA_EXTENSION_URI },
  ], [media]));
  return media;
}

function removeUnusedPptxResourceRelationship(context, relationshipId) {
  if (!relationshipId || referencedPptxRelationshipIds(context.slideRoot).has(relationshipId)) return;
  const relationship = context.slide.relationships.find(({ id }) => id === relationshipId);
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

function applyPptxReplaceMediaEdit(entries, command, media) {
  const context = slideEditContext(entries, command.slideId);
  const picture = requiredShape(context.slideRoot, command.shapeId);
  if (picture.name.localName !== 'pic') throw new TypeError(`PPTX shape is not ${media.label}: ${command.shapeId}`);
  const mediaElement = media.elementNames
    .map((localName) => firstDescendant(picture, localName))
    .find(Boolean);
  const relationshipId = relationshipReferences(mediaElement)[0];
  const relationship = context.slide.relationships.find(({ id }) => id === relationshipId);
  const relationshipKind = relationship?.type.slice(relationship.type.lastIndexOf('/') + 1);
  if (!relationship || !media.relationshipKinds.includes(relationshipKind)) {
    throw new Error(`PPTX ${media.label} relationship is missing: ${command.shapeId}`);
  }
  const bytes = media.bytes(command);
  const extension = media.formats[command.mimeType];
  const mediaDirectory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'media');
  const mediaPart = allocatePart(entries, mediaDirectory, media.stem, `.${extension}`);
  entries.set(mediaPart, bytes);
  updateOoxmlContentTypes(entries, { defaults: { [extension]: command.mimeType } });
  const extensionMedia = powerpoint2010Media(picture);
  const extensionRelationshipId = relationshipReferences(extensionMedia)[0];
  const extensionRelationship = context.slide.relationships.find(({ id }) => id === extensionRelationshipId);
  if (extensionRelationship && (extensionRelationship.targetMode !== relationship.targetMode
    || extensionRelationship.resolvedTarget !== relationship.resolvedTarget)) {
    throw new Error(`PPTX ${media.label} extension relationship does not match its media source: ${command.shapeId}`);
  }
  const selectedReferences = new Map([[mediaElement, relationship.id]]);
  if (extensionRelationship) selectedReferences.set(extensionMedia, extensionRelationship.id);
  const sharedIds = new Set();
  for (const element of [context.slideRoot, ...allDescendants(context.slideRoot)]) {
    for (const item of element.attributes) {
      if ((item.name.localName === 'id' || item.name.localName === 'embed' || item.name.localName === 'link')
        && item.name.namespaceUri.includes('/relationships') && selectedReferences.get(element) !== item.value) {
        sharedIds.add(item.value);
      }
    }
  }
  const relationshipUpdates = [];
  const replacements = new Map();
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
