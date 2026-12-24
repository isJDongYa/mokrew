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
import type { SlideEditContext } from '../presentation/editorXmlSupport.js';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { firstChildInNamespace, insertBeforeNamedChildren, requiredShape, shapeIdentity, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxClipboardDrawings(entries: Map<string, Uint8Array>, edit: Extract<import('../presentationTypes.js').ShapeStructureEdit, {kind:'insertClipboardShapes'}>) {
  const context = slideEditContext(entries, edit.slideId);
  const { presentationml } = context.inspection.profile;
  const common = firstChildInNamespace(context.slideRoot, 'cSld', presentationml);
  const tree = firstChildInNamespace(common, 'spTree', presentationml);
  if (!tree) throw new Error('PPTX clipboard destination has no drawing tree');
  writePptxClipboardDependencies(entries, context, edit);
  for (const shape of edit.drawings) {
    const parentId = edit.parents?.[shapeIdentity(shape)];
    const parent = parentId ? requiredShape(context.slideRoot, parentId) : tree;
    if (parentId && parent.name.localName !== 'grpSp') throw new Error('PPTX clipboard destination is not a group');
    insertBeforeNamedChildren(parent, cloneOoxmlNode(shape), ['extLst']);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function writePptxClipboardDependencies(entries: Map<string, Uint8Array>, context: SlideEditContext, edit: import('../presentationTypes.js').ClipboardDependencies) {
  const overrides: Record<string, string> = {};
  for (const part of edit.parts) {
    const decoded = Buffer.from(part.dataBase64, 'base64');
    const existing = entries.get(part.partPath);
    if (existing && !decoded.equals(existing)) throw new Error('PPTX clipboard dependency part already exists: ' + part.partPath);
    if (!existing) entries.set(part.partPath, decoded);
    overrides[part.partPath] = part.mimeType;
  }
  if (edit.parts.length) updateOoxmlContentTypes(entries, { overrides });
  for (const part of edit.parts) {
    if (part.relationships.length) updateOoxmlRelationships(entries, part.partPath, { upsert: part.relationships });
  }
  if (edit.relationships.length) {
    const existing = new Set(context.slide.relationships.map((relation) => relation.id));
    if (edit.relationships.some(relation => existing.has(relation.id))) throw new Error('PPTX clipboard relationship ID is already in use');
    updateOoxmlRelationships(entries, context.slide.partPath, { upsert: edit.relationships });
  }
}
