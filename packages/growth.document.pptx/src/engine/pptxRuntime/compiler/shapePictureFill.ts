import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PictureFillAsset, ShapePictureFill } from '../ast/pictureFills.js';
import { reconcilePptxTextRelationships } from '../presentation/editorTextTransition.js';
import {
  ensureShapeProperties, firstChildInNamespace, referencedPptxRelationshipIds, relativeTarget,
  requiredShape, setPaintElement, slideEditContext,
} from '../presentation/editorXmlSupport.js';
import { pictureFillElement, pictureFillRect, writePictureFillPlacement } from '../presentation/pictureFillMarkup.js';

export function writePptxShapePictureFill(entries: Map<string, Uint8Array>, slideId: string, shapeId: string,
  fill: ShapePictureFill, asset?: PictureFillAsset) {
  const context = slideEditContext(entries, slideId);
  const { profile } = context.inspection;
  const shape = requiredShape(context.slideRoot, shapeId);
  const properties = ensureShapeProperties(shape, profile);
  const previous = firstChildInNamespace(properties, 'blipFill', profile.drawingml);
  const previousIds = previous ? referencedPptxRelationshipIds(previous) : new Set();
  const relationships = [];
  let picture;

  if (asset) {
    const part = fill.partPath;
    const id = fill.relationshipId;
    if (!part || !id) throw new Error('PPTX picture fill asset is missing its part or relationship');
    const bytes = Buffer.from(asset.dataBase64, 'base64');
    const current = entries.get(part);
    if (current && !bytes.equals(current)) throw new Error('PPTX picture fill asset conflicts with an authored part');
    const link = context.slide.relationships.find((candidate: { id: string }) => candidate.id === id);
    if (link && (!previousIds.has(id) || link.type !== profile.documentRelationships + '/image' || link.targetMode !== 'Internal')) {
      throw new Error('PPTX picture fill asset conflicts with an authored relationship');
    }
    if (!current) entries.set(part, bytes);
    if (ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, part) !== asset.mimeType) {
      updateOoxmlContentTypes(entries, { overrides: { [part]: asset.mimeType } });
    }
    relationships.push({
      id, type: profile.documentRelationships + '/image',
      target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal',
    });
    const blip = pictureFillElement(profile, 'blip');
    setOoxmlAttribute(blip, ooxmlName('r', 'embed', profile.relationshipAttributes), id);
    picture = pictureFillElement(profile, 'blipFill', {}, [blip, pictureFillRect(profile, 'srcRect', fill.sourceBounds)]);
  } else {
    if (!previous || !firstChildInNamespace(previous, 'blip', profile.drawingml)) {
      throw new Error('PPTX object has no picture fill to update');
    }
    picture = cloneOoxmlNode(previous);
  }
  writePictureFillPlacement(picture, fill, profile);
  setOoxmlAttribute(properties, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), profile.drawingml);
  setOoxmlAttribute(properties, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
  setPaintElement(properties, picture);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  reconcilePptxTextRelationships(context, previousIds, relationships);
}
