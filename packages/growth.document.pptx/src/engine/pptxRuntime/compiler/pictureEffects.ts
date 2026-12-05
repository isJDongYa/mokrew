import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { isPictureBlipExtension } from '../ast/pictureEffectMarkup.js';
import type { PictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import { firstChildInNamespace, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxPictureEffects(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, markup: PictureEffectMarkup) {
  const { slide, slideDocument, slideRoot, inspection } = slideEditContext(entries, slideId);
  const picture = requiredShape(slideRoot, shapeId);
  const { presentationml, drawingml } = inspection.profile;
  const fill = firstChildInNamespace(picture, 'blipFill', presentationml);
  const blip = firstChildInNamespace(fill, 'blip', drawingml);
  if (picture.name.localName !== 'pic' || !blip || markup.namespace !== drawingml) {
    throw new TypeError(`PPTX shape is not a still image: ${shapeId}`);
  }
  const extensions = blip.children.filter((node: PictureEffectMarkup['children'][number]) => isPictureBlipExtension(node, drawingml));
  const effects = markup.children.flatMap(node => {
    if (!isPictureBlipExtension(node, drawingml)) return [cloneOoxmlNode(node)];
    return extensions.splice(0, 1);
  });
  blip.children = [...effects, ...extensions];
  writeArchiveText(entries, slide.partPath, serializeOoxmlXml(slideDocument));
}
