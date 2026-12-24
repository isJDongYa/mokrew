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
import {OOXML_NAMESPACE as ns,SUPPORTED_XLSX_NAMESPACES} from '@mokrew/document/opc/ooxml/namespaces';
import {processMarkupCompatibility} from '@mokrew/document/opc/ooxml/mce';
import {ooxmlContentTypeForPart,type parseOoxmlPackageModel} from '@mokrew/document/opc/ooxml/packageModel';
import {childOoxmlElements,getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {inspectXlsxPartTree} from '../opc/partTrees.js';
import type {XmlElement as Element} from './xmlMappedFields.js';

export type {Element};
export type Graph=ReturnType<typeof parseOoxmlPackageModel>;
export type Archive=ReadonlyMap<string,Uint8Array>;
export type Sheet={id:string;name:string;kind:string;partPath:string};
export type Profile={spreadsheetml:string;documentRelationships:string};
export type Part={sourcePart:string;partPath:string;relationshipId:string};
export type Issue={partPath:string;relationshipId:string;reason:string;severity:'error'|'ignored';cell?:string;scriptIndex?:number};
export const attr=(e:Element,key:string,uri='')=>getOoxmlAttribute(e,uri,key);
export const children=(e:Element,uri?:string,key?:string)=>childOoxmlElements(e,uri,key);
export const text=(e:Element)=>e.children.map(n=>n.kind==='text'||n.kind==='cdata'?n.value:'').join('');

export function xmlRoot(entries:Archive,path:string,namespace:string,key:string,extraNamespace?:string):Element {
  const supported=extraNamespace?new Set([...SUPPORTED_XLSX_NAMESPACES,extraNamespace]):SUPPORTED_XLSX_NAMESPACES;
  const tree=processMarkupCompatibility(inspectXlsxPartTree(entries,path),supported);
  const root=childOoxmlElements(tree,namespace,key)[0];
  if(!root)throw new Error('expected '+key+' root');
  return root;
}
export function structure(e:Element,attrs:readonly string[],keys:readonly string[],repeat?:string) {
  if(e.attributes.some(({name})=>name.namespaceUri!==ns.xmlns&&
      (name.namespaceUri||!attrs.includes(name.localName))))throw new Error('unexpected attribute on '+e.name.localName);
  if(text(e).trim())throw new Error('unexpected text in '+e.name.localName);
  let previous=-1;
  for(const part of children(e)){
    const key=part.name.localName;
    const at=part.name.namespaceUri===e.name.namespaceUri?keys.indexOf(key):-1;
    if(at<0||at<previous||(at===previous&&key!==repeat))throw new Error('unexpected child of '+e.name.localName);
    previous=at;
    if(key==='extLst'&&children(part).some(ext=>ext.name.namespaceUri!==ns.spreadsheetml||
      ext.name.localName!=='ext'||children(ext).length!==1))throw new Error('invalid extension list');
  }
}
export function validGuid(value:string){
  return /^\{[0-9A-F]{8}-(?:[0-9A-F]{4}-){3}[0-9A-F]{12}\}$/u.test(value);
}
export function guid(e:Element,key:string) {
  const raw=attr(e,key)?.trim();
  if(!raw||!validGuid(raw))throw new Error('invalid '+key+' GUID');
  return raw;
}
export function flag(e:Element,key:string) {
  const value=attr(e,key)?.trim()??'false';
  if(!['true','false','1','0'].includes(value))throw new Error('invalid '+key+' boolean');
  return value==='true'||value==='1';
}

// Match the complete role and resolved OPC target. Extension paths and suffixes
// are not prescribed. Include orphaned declarations for save diagnostics.
export function linkedParts(entries:Archive,graph:Graph,role:string,mime:string) {
  const declared=(value:unknown)=>typeof value==='string'&&value.toLowerCase()===mime;
  const hasType=Object.values(graph.contentTypes.overrides).some(declared)||Object.values(graph.contentTypes.defaults).some(declared);
  const typed=(path:string)=>declared(ooxmlContentTypeForPart(graph.contentTypes,path));
  const parts:Part[]=[],issues:Issue[]=[],claimed=new Set<string>();
  for(const set of graph.relationshipSets)for(const rel of set.relationships){
    if(rel.type!==role)continue;
    const sourcePart=set.sourcePart,partPath=rel.resolvedTarget;
    if(rel.targetMode!=='Internal'||!entries.has(partPath)){
      issues.push({partPath:sourcePart,relationshipId:rel.id,reason:'expected internal part',severity:'error'});
    }else if(!typed(partPath)){
      issues.push({partPath,relationshipId:rel.id,reason:'incorrect content type',severity:'error'});
    }else{
      claimed.add(partPath);
      parts.push({sourcePart,partPath,relationshipId:rel.id});
    }
  }
  if(hasType)for(const path of entries.keys())if(!claimed.has(path)&&typed(path))
    issues.push({partPath:path,relationshipId:'',reason:'missing source relationship',severity:'error'});
  return {parts,issues};
}
export function validateLinkedParts(catalog:{issues:Issue[]}|undefined,label:string){
  const issue=catalog?.issues.find(item=>item.severity==='error');
  if(issue)throw new Error(issue.partPath+'#'+issue.relationshipId+': '+label+' '+issue.reason);
}
