import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import type { PictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import { firstChildInNamespace } from '../presentation/editorXmlSupport.js';

type Syntax = PictureEffectMarkup['children'][number];

export function activePptxPictureBlip(slideRoot: Syntax, picture: Syntax, presentationml: string, drawingml: string) {
  const directBlip = (shape: Syntax | undefined) => firstChildInNamespace(firstChildInNamespace(shape as Parameters<typeof firstChildInNamespace>[0], 'blipFill', presentationml), 'blip', drawingml);
  const direct = directBlip(picture);
  if (direct) return direct;
  let activePicture: Syntax | undefined;
  const rawBlips = new WeakMap<Syntax, Syntax>();
  processMarkupCompatibility({ kind: 'document', children: [slideRoot as import("@mokrew/document/opc/ooxml/index").OoxmlXmlElement] }, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true,
    onElement(source: Syntax, projected: Syntax) {
      if (source === picture) activePicture = projected;
      if (source.name?.namespaceUri === drawingml && source.name.localName === 'blip') rawBlips.set(projected, source);
    },
  });
  const selected = directBlip(activePicture);
  return selected && rawBlips.get(selected);
}
