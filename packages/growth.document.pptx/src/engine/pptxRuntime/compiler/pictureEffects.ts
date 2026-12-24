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
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { isPictureBlipExtension } from '../ast/pictureEffectMarkup.js';
import type { PictureEffectMarkup } from '../ast/pictureEffectMarkup.js';
import { requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';
import { activePptxPictureBlip } from './pictureMarkup.js';

export function writePptxPictureEffects(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, markup: PictureEffectMarkup) {
  const { slide, slideDocument, slideRoot, inspection } = slideEditContext(entries, slideId);
  const picture = requiredShape(slideRoot, shapeId);
  const { presentationml, drawingml } = inspection.profile;
  const blip = activePptxPictureBlip(slideRoot, picture, presentationml, drawingml);
  if (picture.name.localName !== 'pic' || !blip || markup.namespace !== drawingml) {
    throw new TypeError(`PPTX shape is not a still image: ${shapeId}`);
  }
  const extensions = blip.children.filter(node => isPictureBlipExtension(node, drawingml));
  const effects = markup.children.flatMap(node => {
    if (!isPictureBlipExtension(node, drawingml)) return [cloneOoxmlNode(node)];
    return extensions.splice(0, 1);
  });
  blip.children = [...effects, ...extensions];
  writeArchiveText(entries, slide.partPath, serializeOoxmlXml(slideDocument));
}
