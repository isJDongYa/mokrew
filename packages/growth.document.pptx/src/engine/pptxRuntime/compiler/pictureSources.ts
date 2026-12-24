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
import type { ShapeStructureEdit } from '../presentationTypes.js';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { replacePptxPictureBlip } from '../ast/pictureCreation.js';
import { firstDescendant,
  relativeTarget, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';
import { activePptxPictureBlip } from './pictureMarkup.js';
import { writePptxContentDrawing } from './placeholderContent.js';

type PictureSourcesEdit = Extract<ShapeStructureEdit, { kind: 'insertPicture' | 'replacePicture' | 'paintPicture' }>;

export function writePptxPictureSources(entries: Map<string, Uint8Array>, edit: PictureSourcesEdit) {
  const context = slideEditContext(entries, edit.slideId);
  const { profile, packageModel } = context.inspection;
  const retired: (string | undefined)[] = [];
  if (edit.kind === 'insertPicture') {
    const tree = firstDescendant(context.slideRoot, 'spTree');
    if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
    if (!edit.syntax) throw new Error('PPTX picture markup is missing: ' + edit.shapeId);
    writePptxContentDrawing(tree, cloneOoxmlNode(edit.syntax), edit.placeholder);
  } else {
    const picture = requiredShape(context.slideRoot, edit.shapeId);
    const blip = activePptxPictureBlip(context.slideRoot, picture, profile.presentationml, profile.drawingml);
    if (picture.name.localName !== 'pic' || !blip) throw new Error(`PPTX shape is not a still image: ${edit.shapeId}`);
    retired.push(...replacePptxPictureBlip(blip, profile, edit));
  }

  const upsert = edit.sources.map<OoxmlRelationshipMutation>((source) => {
    const bytes = Buffer.from(source.dataBase64, 'base64');
    const existing = entries.get(source.partPath);
    if (existing && !bytes.equals(Buffer.from(existing))) throw new Error(`PPTX picture part conflicts with another asset: ${source.partPath}`);
    entries.set(source.partPath, bytes);
    const currentType = ooxmlContentTypeForPart(packageModel.contentTypes, source.partPath);
    if (currentType !== source.mimeType) updateOoxmlContentTypes(entries, currentType
      ? { overrides: { [source.partPath]: source.mimeType } } : { defaults: { [source.extension]: source.mimeType } });
    return { id: source.relationshipId, type: `${profile.documentRelationships}/image`,
      target: relativeTarget(context.slide.partPath, source.partPath), targetMode: 'Internal' };
  });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert });
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return retired;
}
