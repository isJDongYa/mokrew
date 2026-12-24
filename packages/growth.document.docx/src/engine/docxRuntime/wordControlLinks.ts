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
import { optionalField } from '@mokrew/contracts/field-values';
import {childOoxmlElements,getOoxmlAttribute,OOXML_NAMESPACE,parseOoxmlXml} from '@mokrew/document/opc/ooxml/index';
import {wordBoolean} from './parser/wordSchemaValues.js';

import type { OoxmlXmlElement as Node, OoxmlXmlParent as Xml } from '@mokrew/document/opc/ooxml/index';
type Binding = {partPath:string;id:string;type:string};
type WebExtension = {created?:boolean;linked?:boolean;state:string;bindings?:Binding[]};
type Control = {id?:string;webExtension?:WebExtension};
type Package = {
  relationshipsBySource?: ReadonlyMap<string,readonly {type:string;targetMode:string;resolvedTarget?:string}[]>;
  partTypes:ReadonlyMap<string,string>;
  readXmlPart?(path:string):{tree:Xml};
  readText(path:string):string|null|undefined;
};
const extension='http://schemas.microsoft.com/office/webextensions/webextension/2010/11';
const relation='http://schemas.microsoft.com/office/2011/relationships/';
const children=(node:Xml,ns:string,name:string):Node[]=>childOoxmlElements(node,ns,name);
const attr=(node:Node,key:string):string|undefined=>getOoxmlAttribute(node,'',key);

export function controlWebExtension(properties:Node): WebExtension | undefined {
  // MS-DOCX §2.5.1.12–13. The presence of the creation flag wins,
  // including an explicit false. CT_OnOff uses Word's val attribute.
  const created=children(properties,OOXML_NAMESPACE.word2012,'webExtensionCreated')[0];
  const linked=children(properties,OOXML_NAMESPACE.word2012,'webExtensionLinked')[0];
  if(!created && !linked)return;
  const enabled=(node?:Node)=>{
    if(!node)return;
    const value=getOoxmlAttribute(node,properties.name.namespaceUri,'val');
    return value===undefined ? true : wordBoolean(value,properties.name.namespaceUri);
  };
  const on=enabled(created??linked);
  return {...optionalField('created', enabled(created)),...optionalField('linked', enabled(linked)),
    state:on===undefined?'unknown':!on?'unbound':created?'created':'linked'};
}

function bindingList(tree:Xml) {
  const root=children(tree,extension,'webextension')[0];
  return root ? children(root,extension,'bindings') : [];
}

// A binding's appref is the numeric content control ID. Never chase an
// external relationship or infer ownership from the extension file name.
export function attachControlLinks(pkg:Package,main:string,controls:Control[]) {
  if(!pkg.relationshipsBySource || !controls.some(c=>c.webExtension))return;
  const paths=new Set<string>();
  const sources=new Set(['',main]);
  for(const source of sources)for(const item of pkg.relationshipsBySource.get(source)??[]){
    const to=item.resolvedTarget;
    if(!to||item.targetMode!=='Internal')continue;
    if(item.type===relation+'webextensiontaskpanes' && pkg.partTypes.get(to)==='application/vnd.ms-office.webextensiontaskpanes+xml')
      sources.add(to);
    if(item.type===relation+'webextension' && pkg.partTypes.get(to)==='application/vnd.ms-office.webextension+xml')
      paths.add(to);
  }
  const refs=new Map<string,Binding[]>();
  for(const partPath of paths){
    const tree=pkg.readXmlPart?.(partPath)?.tree;
    const source=tree ? undefined : pkg.readText(partPath);
    const data=tree??(source ? parseOoxmlXml(source,partPath) : undefined);
    if(!data)continue;
    for(const list of bindingList(data))for(const entry of children(list,extension,'binding')){
      const owner=attr(entry,'appref');
      if(!owner)continue;
      const matches=refs.get(owner)??[];
      matches.push({partPath,id:attr(entry,'id')??'',type:attr(entry,'type')??''});
      refs.set(owner,matches);
    }
  }
  for(const item of controls){
    if(!item.webExtension||!item.id)continue;
    const bindings=refs.get(item.id);
    if(bindings)item.webExtension.bindings=bindings;
  }
}

export function removeControlLinks(tree:Xml,owner:string) {
  let count=0;
  for(const list of bindingList(tree)){
    const targets=new Set(children(list,extension,'binding').filter(node=>attr(node,'appref')===owner));
    list.children=list.children.filter(node=>node.kind!=='element'||!targets.has(node));
    count+=targets.size;
  }
  if(!count)throw new Error('The control binding changed. Reopen the document before removing the control.');
}
