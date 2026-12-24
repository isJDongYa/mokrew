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
import type { OoxmlXmlNode, OoxmlXmlElement as Element } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { xlsxWorksheetChildOrder } from './worksheetSchema.js';
import { readXlsxXmlSpace } from './xmlSpace.js';

type DataRef = {sheet?:string; ref?:string; name?:string; relationshipId?:string};
export type DataConsolidation = {
  function:string; topLabels:boolean; startLabels:boolean; link:boolean;
  refs:readonly DataRef[]; xmlSpace?:'default'|'preserve';
};

const attr=(node:Element,key:string):string|undefined=>getOoxmlAttribute(node,'',key);
const flag=(value?:string)=>value==='true'||value==='1';
const assign=(node:Element | ReturnType<typeof ooxmlElement>,key:string,value:string|undefined)=>setOoxmlAttribute(node,ooxmlName('',key,''),value);
const relationship=(node:Element):string|undefined=>getOoxmlAttribute(node,ns.relationshipAttributes,'id')
  ?? getOoxmlAttribute(node,ns.strictRelationshipAttributes,'id');

export function readConsolidation(root:Element):DataConsolidation|undefined {
  const main=root.name.namespaceUri;
  const item=firstOoxmlElement(root,main,'dataConsolidate');
  if (!item) return;
  const xmlSpace=readXlsxXmlSpace(item,'dataConsolidate');
  const list=firstOoxmlElement(item,main,'dataRefs');
  const refs=list ? (childOoxmlElements(list,main,'dataRef')).map((entry:Element)=>{
    const sheet=attr(entry,'sheet'),ref=attr(entry,'ref'),name=attr(entry,'name'),relationshipId=relationship(entry);
    return Object.freeze({...(sheet!==undefined && {sheet}),...(ref!==undefined && {ref}),
      ...(name!==undefined && {name}),...(relationshipId!==undefined && {relationshipId})});
  }) : [];
  return Object.freeze({function:attr(item,'function')??'sum',topLabels:flag(attr(item,'topLabels')),
    ...(xmlSpace!==undefined && {xmlSpace}),
    startLabels:flag(attr(item,'startLabels')??attr(item,'leftLabels')),link:flag(attr(item,'link')),refs:Object.freeze(refs)});
}

// One worksheet stores its last consolidation settings. Cell formulas in
// earlier reports are independent and continue to link to their own sources.
export function writeConsolidation(root:Element,settings:DataConsolidation) {
  const main=root.name.namespaceUri;
  const element=(name:string)=>ooxmlElement(ooxmlName(root.name.prefix,name,main));
  let item=firstOoxmlElement(root,main,'dataConsolidate');
  if (!item) {
    item=element('dataConsolidate');
    const order=xlsxWorksheetChildOrder('dataConsolidate');
    if (order===undefined) throw new Error('Missing worksheet schema order for dataConsolidate');
    const next=root.children.findIndex(child=>child.kind==='element' && child.name.namespaceUri===main
      && (xlsxWorksheetChildOrder(child.name.localName)??Number.MAX_SAFE_INTEGER)>order);
    root.children.splice(next<0?root.children.length:next,0,item);
  }
  assign(item,'function',settings.function);
  if (settings.xmlSpace!==undefined) setOoxmlAttribute(item,ooxmlName('xml','space',ns.xml),settings.xmlSpace);
  assign(item,'topLabels',settings.topLabels?'1':'0');
  assign(item,'link',settings.link?'1':'0');
  assign(item,'leftLabels',main===ns.spreadsheetml?(settings.startLabels?'1':'0'):undefined);
  assign(item,'startLabels',main===ns.strictSpreadsheetml?(settings.startLabels?'1':'0'):undefined);
  const list=element('dataRefs');
  assign(list,'count',String(settings.refs.length));
  for (const {sheet,ref} of settings.refs) {
    if (!sheet || !ref) throw new Error('Expected a local consolidation source');
    const entry=element('dataRef');
    assign(entry,'sheet',sheet);
    assign(entry,'ref',ref);
    list.children.push(entry);
  }
  const previous=firstOoxmlElement(item,main,'dataRefs');
  if (previous) item.children[item.children.indexOf(previous)]=list;
  else item.children.push(list);
}

export function rewriteConsolidationSources(node:Element,from:string,to:string|null|((ref:string)=>string|undefined)) {
  const main=node.name.namespaceUri;
  if (node.name.localName!=='dataRefs' || main!==ns.spreadsheetml && main!==ns.strictSpreadsheetml) return false;
  const refs=childOoxmlElements(node,main,'dataRef');
  const local=refs.filter(item=>relationship(item)===undefined && attr(item,'sheet')?.toLowerCase()===from.toLowerCase());
  if (!local.length) return false;
  const removed=new Set<OoxmlXmlNode>();
  let changed=false;
  for(const item of local){
    const key=typeof to==='function'?'ref':'sheet';
    const before=attr(item,key);
    if(!before)continue;
    const after=typeof to==='function'?to(before):to;
    if(after===before)continue;
    if(after===null||after===undefined)removed.add(item);
    else assign(item,key,after);
    changed=true;
  }
  if(removed.size){
    node.children=node.children.filter(item=>!removed.has(item));
    if (attr(node,'count')!==undefined) assign(node,'count',String(refs.length-removed.size));
  }
  return changed;
}
