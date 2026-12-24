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
import type { OoxmlRelationshipMutation } from '@mokrew/document/opc/ooxml/index';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlElement, ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { createPptxInkDrawing } from '../ast/ink.js';
import { createPptxPictureMarkup, writePptxPictureSourceMarkup } from '../ast/pictureCreation.js';
import { firstDescendant, insertBeforeNamedChildren, relativeTarget, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxInkInsertion(entries: Map<string, Uint8Array>, insertion: Extract<import('../presentationTypes.js').ShapeStructureEdit, {kind: 'insertInk'}>) {
  const { slideId, shapeId, bounds, source, thumbnail } = insertion;
  const context = slideEditContext(entries, slideId);
  const { profile } = context.inspection;
  const tree = firstDescendant(context.slideRoot, 'spTree');
  if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const text = serializeOoxmlXml({ kind: 'document', declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
    children: [source.syntax] });
  const resources = [
    { asset: source, role: 'customXml', bytes: Buffer.from(text, 'utf8') },
    { asset: thumbnail, role: 'image', bytes: Buffer.from(thumbnail.dataBase64, 'base64') },
  ];
  const upsert = resources.map<OoxmlRelationshipMutation>(({ asset, role, bytes }) => {
    const type = `${profile.documentRelationships}/${role}`;
    const existing = context.slide.relationships.find(({ id }: { id: string }) => id === asset.relationshipId);
    if (existing && (existing.targetMode !== 'Internal' || existing.type !== type || existing.resolvedTarget !== asset.partPath)) {
      throw new Error(`PPTX ink relationship already exists: ${asset.relationshipId}`);
    }
    const original = entries.get(asset.partPath);
    if (original && !bytes.equals(original)) throw new Error(`PPTX ink part already exists: ${asset.partPath}`);
    if (!original) entries.set(asset.partPath, bytes);
    return { id: asset.relationshipId, type, targetMode: 'Internal', target: relativeTarget(context.slide.partPath, asset.partPath) };
  });
  updateOoxmlContentTypes(entries, { overrides: Object.fromEntries(resources.map(({ asset }) => [asset.partPath, asset.mimeType])) });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert });
  const blip = ooxmlElement(ooxmlName('a', 'blip', profile.drawingml));
  writePptxPictureSourceMarkup(blip, profile, thumbnail.relationshipId);
  const picture = createPptxPictureMarkup(profile, { id: shapeId, bounds, name: 'Ink', description: 'Ink stroke' }, blip);
  const drawing = createPptxInkDrawing(profile, shapeId, source.relationshipId, picture);
  insertBeforeNamedChildren(tree, drawing, ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
