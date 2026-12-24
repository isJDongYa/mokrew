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
import type { OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
export type ElementNode = OoxmlXmlElement;
export type XmlNode = OoxmlXmlNode;

export function documentElement(tree:{children:XmlNode[]}):ElementNode{
  const root = tree.children.find(x => x.kind === 'element');
  if (!root) throw new Error('Missing document element');
  return root;
}
