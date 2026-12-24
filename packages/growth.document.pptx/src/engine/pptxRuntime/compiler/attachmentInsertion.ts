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
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlName, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { PPTX_OLE_GRAPHIC_URI, attachmentPictureFill } from '../ast/attachmentCreation.js';
import type { PptxAttachmentInsertion } from '../ast/attachmentCreation.js';
import { firstDescendant, insertBeforeNamedChildren, relativeTarget, slideEditContext, transformElement } from '../presentation/editorXmlSupport.js';

type XmlName = ReturnType<typeof ooxmlName>;
type XmlAttribute = { name: XmlName; value: string };
type XmlElement = { kind: 'element'; name: XmlName; attributes: XmlAttribute[]; children: XmlElement[] };

export function writePptxAttachmentInsertion(entries: Map<string, Uint8Array>, attachment: PptxAttachmentInsertion): void {
  const { slideId, source, thumbnail } = attachment;
  const context = slideEditContext(entries, slideId);
  const { profile, packageModel } = context.inspection;
  const tree = firstDescendant(context.slideRoot, 'spTree');
  if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
  const resources = [[source, 'oleObject'], [thumbnail, 'image']] as const;
  const relations = resources.map(([asset, role]) => {
    const type = `${profile.documentRelationships}/${role}`;
    const existing = context.slide.relationships.find(({ id }: { id: string }) => id === asset.relationshipId);
    if (existing && (existing.resolvedTarget !== asset.partPath || existing.targetMode !== 'Internal' || existing.type !== type)) {
      throw new Error(`PPTX attachment relationship already exists: ${asset.relationshipId}`);
    }
    const bytes = Buffer.from(asset.dataBase64, 'base64');
    const original = entries.get(asset.partPath);
    if (original && !bytes.equals(original)) throw new Error(`PPTX attachment resource already exists: ${asset.partPath}`);
    if (!original) entries.set(asset.partPath, bytes);
    return { id: asset.relationshipId, type, target: relativeTarget(context.slide.partPath, asset.partPath), targetMode: 'Internal' as const };
  });
  const imageType = ooxmlContentTypeForPart(packageModel.contentTypes, thumbnail.partPath);
  updateOoxmlContentTypes(entries, {
    ...(!imageType ? { defaults: { png: thumbnail.mimeType } } : {}),
    overrides: { [source.partPath]: source.mimeType, ...(imageType && imageType !== thumbnail.mimeType ? { [thumbnail.partPath]: thumbnail.mimeType } : {}) },
  });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: relations });
  insertBeforeNamedChildren(tree, attachmentMarkup(attachment, profile), ['extLst']);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function attachmentMarkup(attachment: PptxAttachmentInsertion, profile: {
  presentationml: string; drawingml: string; relationshipAttributes: string;
}) {
  const { shapeId, fallbackId, name, bounds, source, thumbnail } = attachment;
  const { presentationml: p, drawingml: a, relationshipAttributes: r } = profile;
  const element = (name: XmlName, attributes: XmlAttribute[] = [], children: XmlElement[] = []): XmlElement =>
    ({ kind: 'element', name, attributes, children });
  const presentation = (local: string, attributes?: XmlAttribute[], children?: XmlElement[]) => element(ooxmlName('p', local, p), attributes, children);
  const drawing = (local: string, attributes?: XmlAttribute[], children?: XmlElement[]) => element(ooxmlName('a', local, a), attributes, children);
  const transform = (prefix: 'a' | 'p', namespace: string) => {
    const { name, attributes, children } = transformElement(bounds, profile as Parameters<typeof transformElement>[1], prefix, namespace);
    return element(name, attributes, children as XmlElement[]);
  };
  const plain = (local: string, value: string) => ({ name: ooxmlName('', local, ''), value });
  const relationship = (local: string, value: string) => ({ name: ooxmlName('r', local, r), value });
  const identity = (id: string) => presentation('cNvPr', [plain('id', id), plain('name', name), plain('descr', name)]);
  const picture = presentation('pic', [], [
    presentation('nvPicPr', [], [identity(fallbackId), presentation('cNvPicPr'), presentation('nvPr')]),
    attachmentPictureFill(profile, thumbnail.relationshipId) as XmlElement,
    presentation('spPr', [], [transform('a', a), drawing('prstGeom', [plain('prst', 'rect')], [drawing('avLst')])]),
  ]);
  const object = presentation('oleObj', [relationship('id', source.relationshipId), plain('name', name), plain('progId', 'Package'),
    plain('showAsIcon', '1'), plain('imgW', String(bounds.width)), plain('imgH', String(bounds.height))], [presentation('embed'), picture]);
  return presentation('graphicFrame', ([['p', p], ['a', a], ['r', r]] as const).map(([prefix, value]) =>
    ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: value })), [
    presentation('nvGraphicFramePr', [], [identity(shapeId), presentation('cNvGraphicFramePr'), presentation('nvPr')]),
    transform('p', p),
    drawing('graphic', [], [drawing('graphicData', [plain('uri', PPTX_OLE_GRAPHIC_URI)], [object])]),
  ]);
}
