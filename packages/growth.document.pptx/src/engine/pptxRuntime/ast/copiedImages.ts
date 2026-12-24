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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';

// The caller owns a detached clone. Keep unrelated hyperlinks, external
// images, extension attributes and animation links intact.
export function remapPptxCopiedImages(node: OoxmlXmlElement, namespace: string, links: ReadonlyMap<string, { id: string }>) {
  const remap = (element: OoxmlXmlElement) => {
    for (const { name, value } of [...element.attributes]) {
      const link = name.namespaceUri === namespace && links.get(value);
      if (link) setOoxmlAttribute(element, name, link.id);
    }
  };
  remap(node);
  visitOoxmlElements(node, remap);
}
