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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/index';

export function pageStoryParagraphs(root: OoxmlXmlElement, namespace: string) {
  const word = (node: OoxmlXmlElement, name: string) => node.name.namespaceUri === namespace && node.name.localName === name;
  return childOoxmlElements(root).filter(node => word(node, 'p')).map(paragraph => {
    const slots: OoxmlXmlElement[] = [];
    let fieldDepth = 0;
    for (const run of childOoxmlElements(paragraph).filter(node => word(node, 'r'))) {
      for (const child of childOoxmlElements(run)) {
        if (word(child, 'fldChar')) {
          const type = getOoxmlAttribute(child, namespace, 'fldCharType');
          if (type === 'begin') fieldDepth++;
          if (type === 'end') fieldDepth = Math.max(0, fieldDepth - 1);
        } else if (!fieldDepth && word(child, 't')) {
          slots.push(child);
        }
      }
    }
    return { paragraph, slots };
  });
}

export function pageStoryText(node: OoxmlXmlElement) {
  return node.children.filter(child => child.kind === 'text').map(child => child.value).join('');
}
