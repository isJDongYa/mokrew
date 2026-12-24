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
import type { OoxmlXmlElement, OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { ooxmlName, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { findParent, removeNode } from './editorXmlSupport.js';

// Keep external links, but never pull another slide into a fragment just
// because it is the target of a navigation action.
export function removeImportedLinks(document: OoxmlXmlDocument, ids: Set<string>, slideIds: Set<string>, namespace: string) {
  const remove: OoxmlXmlElement[] = [];
  visitOoxmlElements(document, (node) => {
    const omitted = node.attributes.filter(({ name, value }) => name.namespaceUri === namespace && ids.has(value));
    if (!omitted.length) return;
    if (['hlinkClick', 'hlinkHover', 'hlinkMouseOver'].includes(node.name.localName)) {
      if (!omitted.some(({ value }) => slideIds.has(value))) {
        remove.push(node);
        return;
      }
      setOoxmlAttribute(node, ooxmlName('', 'action', ''), 'ppaction://hlinksldjump');
    }
    for (const { name } of omitted) setOoxmlAttribute(node, name, undefined);
  });
  for (const node of remove) {
    const parent = findParent(document, node);
    if (parent) removeNode(parent, node);
  }
}
