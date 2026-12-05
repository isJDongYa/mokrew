import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { isPictureBlipExtension } from '../ast/pictureEffectMarkup.js';
import type { PictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import { firstChildInNamespace, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

type Syntax = PictureEffectMarkup['children'][number];

function activeBlip(slideRoot: Syntax, picture: Syntax, presentationml: string, drawingml: string) {
  const directBlip = (shape: Syntax | undefined) => firstChildInNamespace(firstChildInNamespace(shape, 'blipFill', presentationml), 'blip', drawingml);
  const direct = directBlip(picture);
  if (direct) return direct;
  let activePicture: Syntax | undefined;
  const rawBlips = new WeakMap<Syntax, Syntax>();
  processMarkupCompatibility({ kind: 'document', children: [slideRoot] }, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true,
    onElement(source: Syntax, projected: Syntax) {
      if (source === picture) activePicture = projected;
      if (source.name?.namespaceUri === drawingml && source.name.localName === 'blip') rawBlips.set(projected, source);
    },
  });
  const selected = directBlip(activePicture);
  return selected && rawBlips.get(selected);
}

export function writePptxPictureEffects(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, markup: PictureEffectMarkup) {
  const { slide, slideDocument, slideRoot, inspection } = slideEditContext(entries, slideId);
  const picture = requiredShape(slideRoot, shapeId);
  const { presentationml, drawingml } = inspection.profile;
  const blip = activeBlip(slideRoot, picture, presentationml, drawingml);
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
