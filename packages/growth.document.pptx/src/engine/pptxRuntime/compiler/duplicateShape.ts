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
import { writePptxDrawingId } from '../presentation/drawingCreationId.js';
import { remapPptxCopiedImages } from '../ast/copiedImages.js';
import { writePptxClipboardDependencies } from './clipboardPaste.js';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allDescendants, allShapeNodes, attribute, directShapeIdentity, ensureTransform, findParent, firstChild, removeNode,
  insertBeforeNamedChildren, requiredShape, slideEditContext, pairedModelDrawing, synchronizeModelFrame,
} from '../presentation/editorXmlSupport.js';

export function writePptxGroupCopy(entries: Map<string, Uint8Array>, edit: Extract<import('../presentationTypes.js').ShapeStructureEdit, { kind: 'presentation.duplicateShape' }>) {
  const context = slideEditContext(entries, edit.slideId);
  const source = requiredShape(context.slideRoot, edit.shapeId);
  const original = edit.pairedModel ? pairedModelDrawing(context.slideRoot, source)?.wrapper : source;
  if (!original) throw new Error('PPTX model could not be paired with its preview');
  const parent = findParent(context.slideRoot, original);
  if (!parent || !['spTree', 'grpSp', 'Choice', 'Fallback'].includes(parent.name.localName)) {
    throw new Error(`PPTX copied group has no native drawing parent: ${edit.shapeId}`);
  }
  const envelope = cloneOoxmlNode(original);
  const duplicate = edit.pairedModel ? firstChild(firstChild(envelope, 'Fallback'), 'pic') : envelope;
  if (!duplicate) throw new Error('PPTX model copy has no fallback');
  const pair = edit.pairedModel && pairedModelDrawing(envelope, duplicate);
  if (edit.pairedModel && !pair) throw new Error('PPTX model copy has an ambiguous fallback');
  const shapeIds = new Map(Object.entries(edit.identities));
  const liveIds = new Set(edit.availableShapeIds);
  const present = new Set<string>();
  for (const element of [envelope, ...allShapeNodes(envelope)]) {
    if (element.name.namespaceUri !== context.inspection.profile.presentationml) continue;
    const identity = directShapeIdentity(element);
    if (!identity) continue;
    const sourceId = attribute(identity, 'id');
    if (!sourceId) continue;
    const copyId = shapeIds.get(sourceId);
    if (!copyId) throw new Error(`PPTX copied group has no assigned AST identity for drawing: ${sourceId}`);
    present.add(sourceId);
    const creation = edit.drawingCreationIds?.[sourceId];
    if (identity && creation) writePptxDrawingId(identity, context.inspection.profile.drawingml, creation);
    setOoxmlAttribute(identity, plain('id'), copyId);
  }
  if (edit.activeShapeIds.some((id: string) => !present.has(id))) {
    throw new Error(`PPTX copied group no longer matches its native drawing subtree: ${edit.shapeId}`);
  }
  for (const endpoint of allDescendants(duplicate).filter(node =>
    node.name.namespaceUri === context.inspection.profile.drawingml && ['stCxn', 'endCxn'].includes(node.name.localName))) {
    const sourceId = attribute(endpoint, 'id');
    const copyId = sourceId && shapeIds.get(sourceId);
    if (copyId) setOoxmlAttribute(endpoint, plain('id'), copyId);
    else if (!sourceId || !liveIds.has(sourceId)) removeNode(findParent(duplicate, endpoint), endpoint);
  }
  for (const shape of pair ? [duplicate, pair.frame] : [duplicate]) {
    const identity = directShapeIdentity(shape);
    if (!identity) throw new Error('PPTX duplicate shape is missing its non-visual identity');
    setOoxmlAttribute(identity, plain('name'), edit.name);
  }
  if (edit.bounds) {
    const transform = source.name.localName === 'grpSp'
      ? firstChild(firstChild(duplicate, 'grpSpPr'), 'xfrm') : ensureTransform(duplicate, context.inspection.profile);
    const offset = firstChild(transform, 'off'), extent = firstChild(transform, 'ext');
    if (!offset || !extent) throw new Error('PPTX duplicated drawing requires an explicit transform');
    for (const field of ['x','y'] as const) setOoxmlAttribute(offset, plain(field), String(edit.bounds[field]));
    setOoxmlAttribute(extent, plain('cx'), String(edit.bounds.width));
    setOoxmlAttribute(extent, plain('cy'), String(edit.bounds.height));
    if (pair) synchronizeModelFrame(pair, transform);
  }
  if (edit.pictures) {
    remapPptxCopiedImages(duplicate, context.inspection.profile.relationshipAttributes, new Map(edit.pictures.links));
    writePptxClipboardDependencies(entries, context, edit.pictures);
  }
  if (edit.append) insertBeforeNamedChildren(parent, envelope, ['extLst']);
  else parent.children.splice(parent.children.indexOf(original) + 1, 0, envelope);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

// A copied slide can include object insertions or copies that existed only
// in the source AST at copy time. Re-key them after materializing that snapshot.
export function writePptxCopiedSlideDrawingIds(entries: Map<string, Uint8Array>, edit: Pick<import('../presentationTypes.js').PresentationEdit, 'allocatedSlideId' | 'drawingCreationIds'>) {
  const context = slideEditContext(entries, edit.allocatedSlideId);
  for (const drawing of allShapeNodes(context.slideRoot)) {
    if (drawing.name.namespaceUri !== context.inspection.profile.presentationml) continue;
    const identity = directShapeIdentity(drawing);
    const id = identity && attribute(identity, 'id');
    const creation = id && edit.drawingCreationIds?.[id];
    if (identity && creation) writePptxDrawingId(identity, context.inspection.profile.drawingml, creation);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

const plain = (name: string) => ooxmlName('', name, '');
