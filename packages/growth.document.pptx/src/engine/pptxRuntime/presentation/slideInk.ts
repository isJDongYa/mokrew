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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { PresentationEdit } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { createPptxInkDrawing, createPptxInkSyntax, PPTX_INK_MIME } from '../ast/ink.js';
import { allocatePart, allocateRelationshipId, findParent, relativeTarget, removeNode, requiredShape,
  shapeIdentity, slideEditContext, validateBounds } from './editorXmlSupport.js';
import { relationshipReferences } from './editorSlideLifecycle.js';
import { applyPptxAddImageEdit, removeUnusedPptxDeletedShapeRelationships } from './editorShapesMedia.js';

export function applyPptxAddInkEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const { slideId, points, color, width, previewBase64 } = command;
  const bounds = validateBounds(command.bounds);
  const ink = createPptxInkSyntax(points, color, width, bounds);
  const original = new Map(entries);
  const id = applyPptxAddImageEdit(entries, { kind: 'presentation.addImage', ...optionalField('slideId', slideId), name: 'Ink', alt: 'Ink stroke', bounds,
    mimeType: 'image/png', ...optionalField('dataBase64', previewBase64) });
  const context = slideEditContext(entries, slideId);
  const { profile } = context.inspection;
  const fallback = requiredShape(context.slideRoot, id);
  const parent = findParent(context.slideRoot, fallback);
  if (!parent) throw new Error('PPTX ink fallback geometry is unavailable');
  const source = allocatePart(entries, posix.join(posix.dirname(context.inspection.parts.presentation), 'ink'), 'ink', '.xml');
  writeArchiveText(entries, source, serializeOoxmlXml({ kind: 'document',
    declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' }, children: [ink] }));
  updateOoxmlContentTypes(entries, { overrides: { [source]: PPTX_INK_MIME } });
  const idForInk = allocateRelationshipId(context.slide.relationships);
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{ id: idForInk, targetMode: 'Internal',
    type: profile.documentRelationships + '/customXml', target: relativeTarget(context.slide.partPath, source) }] });
  parent.children.splice(parent.children.indexOf(fallback), 1, createPptxInkDrawing(profile, id, idForInk, fallback));
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return [...entries].filter(([part, bytes]) => original.get(part) !== bytes).map(([part]) => part);
}

export function applyPptxEraseInkEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const target = requiredShape(context.slideRoot, command.shapeId);
  if (target.name.localName !== 'contentPart') throw new TypeError('PPTX eraser target is not ink');
  const relationship = context.slide.relationships.find((item) => relationshipReferences(target).includes(item.id));
  if (!relationship || relationship.targetMode !== 'Internal'
    || ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, relationship.resolvedTarget) !== PPTX_INK_MIME) {
    throw new TypeError('PPTX eraser target has no InkML part');
  }
  const references = removePptxInkDrawing(context.slideRoot, target);
  removeUnusedPptxDeletedShapeRelationships(context, references);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function removePptxInkDrawing(root: OoxmlXmlElement, target: OoxmlXmlElement) {
  const mc = OOXML_NAMESPACE.markupCompatibility;
  const owner = findParent(root, target);
  if (!owner) throw new Error('PPTX ink parent was not found');
  const alternate = owner.name.namespaceUri === mc && owner.name.localName === 'Choice' && findParent(root, owner);
  if (!alternate || alternate.name.namespaceUri !== mc || alternate.name.localName !== 'AlternateContent') {
    const references = relationshipReferences(target);
    removeNode(owner, target);
    return references;
  }
  const branches = childOoxmlElements(alternate, mc);
  const members = branches.map(branch => ({ branch, children: childOoxmlElements(branch) }));
  const inkId = shapeIdentity(target);
  // An isolated ink carrier pairs one contentPart with one fallback drawing, even when their IDs differ.
  if (members.every(({ children }) => children.length === 0 || children.length === 1 && ['contentPart', 'pic', 'sp'].includes(itemAt(children, 0).name.localName))) {
    const references = relationshipReferences(alternate);
    removeNode(findParent(root, alternate), alternate);
    return references;
  }
  // In a carrier with neighboring objects remove only representations sharing the ink's native identity.
  const references = new Set<string>();
  for (const { branch, children } of members) {
    for (const child of children) {
      if (child !== target && shapeIdentity(child) !== inkId) continue;
      for (const id of relationshipReferences(child)) references.add(id);
      removeNode(branch, child);
    }
  }
  return [...references];
}
