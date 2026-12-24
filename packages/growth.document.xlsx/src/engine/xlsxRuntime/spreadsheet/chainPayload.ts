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
import type { XmlElement } from './xmlMappedFields.js';

const chainAttributes = new Set(['r','ref','i','l','s','t','a']);
type Node = XmlElement['children'][number];

// The ordinary chain is a derived ordering. A producer may also attach
// application data to its root, entries or extension list. Inspect the source
// tree, since a compatibility projection can hide those attachments.
export function hasChainPayload(document:{children:readonly Node[]}) {
  const root=document.children.find((n):n is XmlElement=>n.kind==='element');
  if(!root)return true;
  const extra=(node:XmlElement,cell=false)=>node.attributes.some(({name})=>
    name.namespaceUri!==OOXML_NAMESPACE.xmlns &&
    (!cell || !!name.namespaceUri || !chainAttributes.has(name.localName)));
  const content=(node:Node)=>node.kind!=='text' || !!node.value.trim();
  return extra(root) || root.children.some(child=>{
    if(child.kind!=='element')return content(child);
    if(child.name.namespaceUri!==root.name.namespaceUri)return true;
    const entry=child.name.localName==='c';
    return (!entry && child.name.localName!=='extLst') || extra(child,entry) || child.children.some(content);
  });
}

export function refuseChainRewrite(partPath:string):never {
  throw Object.assign(new Error('计算链中含有无法安全改写的附加内容，已保留原始数据。'),
    {code:'XLSX_OPAQUE_CALCULATION_CHAIN',partPath});
}
