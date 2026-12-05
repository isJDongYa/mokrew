// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { removePptxPictureSources, writePptxPictureSourceMarkup } from '../ast/pictureCreation.js';
import { firstChild, firstDescendant, insertBeforeNamedChildren, relativeTarget, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxPictureSources(entries, edit) {
  const context = slideEditContext(entries, edit.slideId);
  const { profile, packageModel } = context.inspection;
  const [raster, vector] = edit.sources;
  const retired = [];
  if (edit.kind === 'insertPicture') {
    const tree = firstDescendant(context.slideRoot, 'spTree');
    if (!tree) throw new Error(`PPTX slide shape tree is missing: ${context.slide.partPath}`);
    insertBeforeNamedChildren(tree, cloneOoxmlNode(edit.syntax), ['extLst']);
  } else {
    const picture = requiredShape(context.slideRoot, edit.shapeId);
    const blip = firstChild(firstChild(picture, 'blipFill'), 'blip');
    if (picture.name.localName !== 'pic' || !blip) throw new Error(`PPTX shape is not a still image: ${edit.shapeId}`);
    retired.push(...removePptxPictureSources(blip));
    writePptxPictureSourceMarkup(blip, profile, raster.relationshipId, vector?.relationshipId);
  }

  const upsert = edit.sources.map(source => {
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
