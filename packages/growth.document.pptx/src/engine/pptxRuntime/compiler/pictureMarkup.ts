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
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import type { OoxmlXmlElement as Syntax } from '@mokrew/document/opc/ooxml/index';
import { firstChildInNamespace } from '../presentation/editorXmlSupport.js';

export function activePptxPictureBlip(slideRoot: Syntax, picture: Syntax, presentationml: string, drawingml: string) {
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
