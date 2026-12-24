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
import {inspectXlsxPartTree} from '../opc/partTrees.js';
import {attr,children,flag,structure,text,type Archive,type Element} from './linkedExtension.js';
import {decodeSpreadsheetText} from './spreadsheetText.js';

export const x14=ns.spreadsheet2010DataValidation;
export const x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
export const x15ac='http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac';
export const externalPr='http://schemas.microsoft.com/office/spreadsheetml/2019/extlinksprops';
export const alternateNs='http://schemas.microsoft.com/office/spreadsheetml/2021/extlinks2021';
export const revision6='http://schemas.microsoft.com/office/spreadsheetml/2016/revision6';
export const revision10='http://schemas.microsoft.com/office/spreadsheetml/2016/revision10';
const revision=ns.spreadsheetRevision2014;
const workbookNamespaces=new Set([...SUPPORTED_XLSX_NAMESPACES,x15,x15ac,revision6,revision10]);
export function workbookRoot(entries:Archive,path:string,sml:string){
  const tree=processMarkupCompatibility(inspectXlsxPartTree(entries,path),workbookNamespaces,{opaqueSpreadsheetExtensions:true});
  const root=tree.children.find((node:{kind:string})=>node.kind==='element') as Element|undefined;
  if(!root||root.name.namespaceUri!==sml||root.name.localName!=='workbook')throw new Error('invalid workbook host');
  return root;
}
export function one(items:Element[],key:string){
  if(items.length>1)throw new Error('duplicate '+key);
  return items[0];
}
export const child=(e:Element,key:string,uri=e.name.namespaceUri)=>one(children(e,uri,key),key);
export function hosted(host:Element,uri:string,key:string,identifier:string){
  const list=child(host,'extLst');
  if(!list)return;
  const nodes:Element[]=[];
  for(const ext of children(list,host.name.namespaceUri,'ext')){
    const node=child(ext,key,uri);
    if(!node)continue;
    if(attr(ext,'uri')?.toUpperCase()!==identifier||children(ext).length!==1)
      throw new Error('invalid extension URI or child count for '+key);
    nodes.push(node);
  }
  return one(nodes,key);
}
export function uint(e:Element,key:string,uri='',fallback?:number){
  const value=attr(e,key,uri)?.trim();
  if(value===undefined&&fallback!==undefined)return fallback;
  const number=Number(value);
  if(!value||!/^[-+]?\d+$/u.test(value)||number<0||number>4294967295)throw new Error('invalid '+key+' unsignedInt');
  return number;
}
export function string(e:Element,key:string,limit?:number){
  const raw=attr(e,key);
  if(raw===undefined)throw new Error('missing '+key);
  const value=decodeSpreadsheetText(raw);
  if(limit!==undefined&&value.length>limit){
    let count=0;
    for(const _ of value)if(++count>limit)throw new Error(key+' is too long');
  }
  return value;
}
export type SourceFeature={kind:string;[key:string]:unknown};
function revisionPointer(e:Element):SourceFeature{
  // §2.6.155, §2.7.31. These are transport metadata, never an editor
  // revision counter. Keep the 64-bit lexical value out of JS Number.
  const rev=attr(e,'revIDLastSave')?.trim();
  if(!rev||!/^[-+]?\d+$/u.test(rev)||BigInt(rev)<0n||BigInt(rev)>18446744073709551615n)
    throw new Error('invalid revIDLastSave');
  string(e,'documentId');
  const ignored=['revIDLastSave','documentId'];
  for(const key of ['coauthVersionLast','coauthVersionMax']){
    if(attr(e,key,revision6)===undefined)continue;
    uint(e,key,revision6);
    ignored.push(key);
  }
  const last=attr(e,'uidLastSave',revision10);
  if(last!==undefined){
    if(!/^\{[0-9A-F]{8}-(?:[0-9A-F]{4}-){3}[0-9A-F]{12}\}$/u.test(last.trim()))throw new Error('invalid uidLastSave GUID');
    ignored.push('uidLastSave');
  }
  if(children(e).length||text(e).trim()||e.attributes.some(({name:n})=>{
    if(n.namespaceUri===ns.xmlns)return false;
    if(!n.namespaceUri)return !['revIDLastSave','documentId'].includes(n.localName);
    if(n.namespaceUri===revision6)return !['coauthVersionLast','coauthVersionMax'].includes(n.localName);
    return n.namespaceUri!==revision10||n.localName!=='uidLastSave';
  }))throw new Error('invalid revisionPtr structure');
  return {kind:'revision-pointer',ignored};
}

// §2.2.4.11. The two workbookPr names have different namespaces and URIs.
// Never publish an absolute file path, user ID or document ID to the Agent.
export function workbookProperties(root:Element,ignore:(reason:string)=>void):SourceFeature[]{
  const items:SourceFeature[]=[];
  const image=hosted(root,x14,'workbookPr','{79F54976-1DA5-4618-B147-4CDE4B953A38}');
  if(image){
    structure(image,['defaultImageDpi','discardImageEditData','accuracyVersion'],[]);
    const defaultImageDpi=uint(image,'defaultImageDpi','',220);
    if(![96,150,220].includes(defaultImageDpi))throw new Error('invalid defaultImageDpi');
    items.push({kind:'workbook-image-properties',defaultImageDpi,
      discardImageEditData:flag(image,'discardImageEditData'),accuracyVersion:uint(image,'accuracyVersion','',0)});
  }
  const chart=hosted(root,x15,'workbookPr','{140A7094-0E35-4892-8432-C4D2E57EDEB5}');
  if(chart){
    structure(chart,['chartTrackingRefBase'],[]);
    items.push({kind:'workbook-chart-properties',chartTrackingRefBase:flag(chart,'chartTrackingRefBase')});
  }
  const location=child(root,'absPath',x15ac);
  if(location){
    structure(location,['url'],[]);
    items.push({kind:'workbook-absolute-path',hasUrl:string(location,'url').length>0});
  }
  // §2.4.72 requires other applications to ignore this marker even when
  // malformed. Its schema diagnostic never blocks an unrelated edit.
  try{
    const pointer=child(root,'revisionPtr',revision);
    if(pointer)items.push(revisionPointer(pointer));
  }catch(error){ignore(error instanceof Error?error.message:'invalid revisionPtr')}
  // §2.2.4.11 spells this in the singular, §2.4.89 and §5.27 in the
  // plural. Preserve the spelling and attach the same inert policy.
  const id='{FCE6A71B-6B00-49CD-AB44-F6B1AE7CDE65}';
  const normal=hosted(root,externalPr,'externalLinksPr',id),alias=hosted(root,externalPr,'externalLinkPr',id);
  if(normal&&alias)throw new Error('conflicting externalLinksPr');
  const links=normal??alias;
  if(links){
    structure(links,['autoRefresh'],[]);
    items.push({kind:'external-links-properties',element:links.name.localName,autoRefresh:flag(links,'autoRefresh')});
  }
  return items;
}
