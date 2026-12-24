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
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { createDocxXmlPartDraft, type DocxXmlPart } from '../ast/xmlPart.js';

const types = '[Content_Types].xml';

// A reader can resolve identical Defaults while a different reader may refuse
// the package. Only collapse plain declarations in an actual edit transaction.
// Preserve a whole group if even one occurrence carries other information.
export function consolidateDocxDefaults(parts: readonly DocxXmlPart[]) {
  const source = parts.find(part => part.path === types);
  if (!source) return;
  const draft = createDocxXmlPartDraft(source);
  const root = firstOoxmlElement(draft.tree, OOXML_NAMESPACE.contentTypes, 'Types');
  if (!root) return;
  const groups = new Map<string, { type: string; extra: object[]; safe: boolean }>();
  for (const node of childOoxmlElements(root, OOXML_NAMESPACE.contentTypes, 'Default')) {
    const raw = getOoxmlAttribute(node, '', 'Extension');
    const type = getOoxmlAttribute(node, '', 'ContentType');
    if (!raw || !type) return;
    const key = raw.trim().toLowerCase();
    const plain = /^[a-zA-Z0-9_-]+$/u.test(raw) && node.attributes.length === 2 && !node.children.length;
    const prior = groups.get(key);
    if (!prior) groups.set(key, { type, extra: [], safe: plain });
    else {
      prior.safe &&= plain && type === prior.type;
      prior.extra.push(node);
    }
  }
  const redundant = new Set<object>();
  for (const { safe, extra } of groups.values()) if (safe) for (const node of extra) redundant.add(node);
  if (!redundant.size) return;
  root.children = root.children.filter((node: object) => !redundant.has(node));
  const part = draft.commit();
  return { path: types, parts: parts.map(item => item === source ? part : item) };
}
