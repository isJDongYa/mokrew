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
import {OOXML_NAMESPACE} from '@mokrew/document/opc/ooxml/namespaces';
import {ooxmlElement,ooxmlName,setOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {attr,children,flag,structure,text,type Element} from './linkedExtension.js';
import {string,uint,x14} from './sourceExtensionHost.js';
import {encodeSpreadsheetText} from './spreadsheetText.js';

const tableUri='{504A1906-F514-4F6F-8877-14C23A59335A}';
const cacheUri='{725AE2AE-9491-48BE-B2B4-4EB974FC3084}';
const limits={altText:25000,altTextSummary:50000} as const;
type Alternative=Partial<Record<keyof typeof limits,string|null>>;
const keys=['altText','altTextSummary'] as const;

// MS-XLSX §§2.2.4.6, 2.2.4.10. Both payloads share their local name
// with the SML host. An unrelated extension's contents are opaque.
function locate(root:Element,key:'table'|'pivotCacheDefinition') {
  const ns=root.name.namespaceUri;
  const uri=key==='table'?tableUri:cacheUri;
  const lists=children(root,ns,'extLst');
  const invalid=():never=>{throw new Error('misplaced or repeated x14:'+key+' extension')};
  let match:{list:Element;ext:Element;node:Element;index:number}|undefined;
  const reserved=(e:Element)=>e.name.namespaceUri===x14&&['table','pivotCacheDefinition'].includes(e.name.localName);
  // Inspect nested SML extension owners, e.g. cacheSource and tableColumn.
  // Stop at foreign payloads and shared item arrays, which are not hosts.
  const pending=[root];
  while(pending.length){
    const parent=pending.pop();
    if (!parent) break;
    for(const part of children(parent)){
      if(reserved(part))invalid();
      if(part.name.namespaceUri!==ns||!part.children.length||part.name.localName==='sharedItems')continue;
      if(part.name.localName==='extLst'){
        if(parent!==root&&children(part).some(ext=>reserved(ext)||children(ext).some(reserved)))invalid();
      }else if(part.name.localName!=='ext')pending.push(part);
    }
  }
  for(const list of lists){
    for(const [index,ext] of children(list).entries()){
      if(reserved(ext))invalid();
      const values=children(ext),owner=attr(ext,'uri')?.trim().toUpperCase();
      if(!values.some(reserved)&&owner!==tableUri&&owner!==cacheUri)continue;
      const node=values[0];
      if(root.name.localName!==key||lists.length!==1||match||ext.name.namespaceUri!==ns||ext.name.localName!=='ext'||
         owner!==uri||values.length!==1||!node||node.name.namespaceUri!==x14||node.name.localName!==key) return invalid();
      // CT_Extension is element-only and its one payload belongs to the
      // extension namespace. Its unknown siblings stay opaque.
      structure(list,[],['ext'],'ext');
      if(text(ext).trim())throw new Error('unexpected text in ext');
      if(ext.attributes.some(({name})=>name.namespaceUri!==OOXML_NAMESPACE.xmlns &&
          (name.namespaceUri||name.localName!=='uri')))throw new Error('unexpected attribute on ext');
      match={list,ext,node,index};
    }
  }
  return match;
}

// §2.6.33. Zero is legal for a standalone cache. Slicer and version
// bindings impose additional constraints when the entire graph is known.
export function cacheProperties(root:Element,path?:string) {
  try {
    const host=locate(root,'pivotCacheDefinition');
    if(!host)return;
    const {node,index}=host;
    structure(node,['pivotCacheId','slicerData','supportSubqueryNonVisual','supportSubqueryCalcMem','supportAddCalcMems'],[]);
    const extensionCacheId=attr(node,'pivotCacheId')===undefined?undefined:uint(node,'pivotCacheId');
    return {index,properties:{...optionalField('extensionCacheId', extensionCacheId),slicerData:flag(node,'slicerData'),
      supportSubqueryNonVisual:flag(node,'supportSubqueryNonVisual'),
      supportSubqueryCalcMem:flag(node,'supportSubqueryCalcMem'),supportAddCalcMems:flag(node,'supportAddCalcMems')}};
  } catch(error){
    if(path)throw new Error(path+': '+(error instanceof Error?error.message:'invalid x14:pivotCacheDefinition'));
    return;
  }
}

// §2.6.35. ST_Xstring escapes are decoded before counting characters.
export function tableAlternative(root:Element,path:string) {
  try {
    const host=locate(root,'table');
    if(!host)return;
    const {node}=host;
    structure(node,keys,[]);
    return Object.freeze({hasAlternativeTextExtension:true,
      ...Object.fromEntries(keys.flatMap(k=>attr(node,k)===undefined?[]:[[k,string(node,k,limits[k])]]))});
  } catch(error){
    throw new Error(path+': '+(error instanceof Error?error.message:'invalid x14:table'));
  }
}

export function editTableAlternative(root:Element,edit:Alternative) {
  if(keys.every(k=>edit[k]===undefined))return;
  const changes=keys.filter(k=>edit[k]!==undefined).map(key=>{
    const value=edit[key];
    if(value===null)return {key};
    if(typeof value!=='string')throw new TypeError('XLSX '+key+' must be a string or null');
    if(value.length>limits[key]) {
      let count=0;
      for(const _ of value)if(++count>limits[key])throw new RangeError('XLSX '+key+' is too long');
    }
    return {key,value:encodeSpreadsheetText(value).replace(/\t/g,'_x0009_').replace(/\n/g,'_x000A_')};
  });
  const ns=root.name.namespaceUri;
  const host=locate(root,'table');
  const node=host?.node??ooxmlElement(ooxmlName('x14','table',x14));
  for(const {key,value} of changes)setOoxmlAttribute(node,ooxmlName('',key,''),value);
  if(keys.every(k=>attr(node,k)===undefined)){
    if(host){
      host.list.children.splice(host.list.children.indexOf(host.ext),1);
      if(!children(host.list).length)root.children.splice(root.children.indexOf(host.list),1);
    }
    return;
  }
  if(host)return;
  setOoxmlAttribute(node,ooxmlName('xmlns','x14',OOXML_NAMESPACE.xmlns),x14);
  let list=children(root,ns,'extLst')[0];
  if(!list){
    list=ooxmlElement(ooxmlName(root.name.prefix,'extLst',ns));
    root.children.push(list);
  }
  const ext=ooxmlElement(ooxmlName(list.name.prefix,'ext',ns));
  setOoxmlAttribute(ext,ooxmlName('','uri',''),tableUri);
  ext.children.push(node);
  list.children.push(ext);
}
