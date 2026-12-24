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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import type { XmlElement } from './xmlMappedFields.js';

const payloads=new Set(['v','f','is']);
const formulaAttributes=new Set(['t','aca','ref','dt2D','dtr','del1','del2','r1','r2','ca','si','bx']);
const richElements=new Set(['is','r','rPr','t','rPh','phoneticPr','rFont','charset','family','b','i',
  'strike','outline','shadow','condense','extend','color','sz','u','vertAlign','scheme']);
const richAttributes=new Set(['val','sb','eb','fontId','type','alignment','auto','indexed','rgb','theme','tint']);

// Inspect the original payload before markup compatibility removes unknown
// attributes or selects a branch. Siblings such as extLst are not replaced.
function unsupported(node:XmlElement, namespace:string, rich:boolean):boolean {
  if(node.name.namespaceUri!==namespace || rich && !richElements.has(node.name.localName)) return true;
  const known=rich ? richAttributes : node.name.localName==='f' ? formulaAttributes : undefined;
  for(const {name} of node.attributes) {
    if(name.namespaceUri===ns.xmlns || name.namespaceUri===ns.xml && name.localName==='space') continue;
    if(name.namespaceUri || !known?.has(name.localName)) return true;
  }
  return node.children.some(child=>child.kind==='element' ? !rich || unsupported(child,namespace,true)
    : child.kind!=='text' && child.kind!=='cdata');
}

function protectedPayload(cell:XmlElement,child:XmlElement['children'][number]):child is XmlElement {
  return child.kind==='element' && child.name.namespaceUri===cell.name.namespaceUri &&
    payloads.has(child.name.localName) && unsupported(child,cell.name.namespaceUri,child.name.localName==='is');
}

export function hasOpaqueValue(cell:XmlElement) {
  return cell.children.some(child=>protectedPayload(cell,child));
}

export function opaquePayloads(cell:XmlElement) {
  return cell.children.filter((child):child is XmlElement=>protectedPayload(cell,child));
}

export function refuseOpaqueValue(cell:string):never {
  throw Object.assign(new Error('单元格 '+cell+' 含有无法安全改写的附加数据，原内容已保留。'),
    {code:'XLSX_OPAQUE_CELL_CONTENT',cell,retryable:false});
}
