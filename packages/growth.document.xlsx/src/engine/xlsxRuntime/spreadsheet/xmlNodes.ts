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
// Typed subset shared by the flat grid adapter and local XML queries.
type Name={localName:string;namespaceUri:string;qualifiedName:string;prefix:string};
export type XmlNode=ElementNode|{kind:'text'|'cdata'|'comment'|'processingInstruction';value:string};
export type ElementNode={kind:'element';name:Name;attributes:{name:Name;value:string}[];children:XmlNode[]};
export function documentElement(tree:{children:XmlNode[]}):ElementNode{
  const root=tree.children.find(x=>x.kind==='element');
  if(!root||root.kind!=='element')throw new Error('Missing document element');
  return root;
}
