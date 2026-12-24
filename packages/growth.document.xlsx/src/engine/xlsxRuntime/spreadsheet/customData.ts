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
import { itemAt } from '@mokrew/contracts/field-values';
import { OOXML_NAMESPACE as ns, SUPPORTED_XLSX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart, type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import type { XmlElement } from './xmlMappedFields.js';

type Entries = ReadonlyMap<string,Uint8Array>;
type Model = ReturnType<typeof parseOoxmlPackageModel>;
type Link = Model['relationshipSets'][number]['relationships'][number];
type Profile = {spreadsheetml:string;documentRelationships:string};
type Item = {
  propertiesPart:string;relationshipId:string;storageId:string;extensionCount:number;
  dataPart?:string;dataRelationshipId?:string;connectionIds:number[];
};
type Issue = {code:'XLSX_CUSTOM_DATA';partPath:string;relationshipId:string;reason:string;connectionId?:number};
export type XlsxCustomData = {items:Item[];issues:Issue[]};

// [MS-XLSX] §2.1.2–3 specifies these exact extension URIs even when the
// surrounding workbook changes OOXML family. These are not customXml stores.
const dataRole=ns.relationshipAttributes+'/customData';
const propsRole=ns.relationshipAttributes+'/customDataProps';
export const isCustomDataRelationship=(type:string)=>type===dataRole||type===propsRole;
export const customDataPropsType='application/vnd.openxmlformats-officedocument.customdataproperties+xml';
const dataType='application/binary';
const x14=ns.spreadsheet2010DataValidation;
const connectionExtensions=new Set(['{D79990A0-CA42-45E3-83F4-45C500A0EAA5}','{DE250136-89BD-433C-8126-D09CA5730AF9}']);
const child=(node:XmlElement,uri:string,key?:string)=>childOoxmlElements(node,uri,key);
const attr=(node:XmlElement,key:string)=>getOoxmlAttribute(node,'',key);
const extraAttr=(node:XmlElement,allowed?:string)=>node.attributes.some(({name})=>
  name.namespaceUri!==ns.xmlns&&(!!name.namespaceUri||name.localName!==allowed));
const nonblank=(node:XmlElement)=>node.children.some(n=>(n.kind==='text'||n.kind==='cdata')&&n.value.trim());
const definedPart=/^application\/vnd\.ms-excel\.(?:controlproperties|slicercache|slicer|timelinecache|timeline|survey|rdrichvalue|rdrichvaluestructure|rdarray|richstyles|rdsupportingpropertybag|rdsupportingpropertybagstructure|rdrichvaluetypes|threadedcomments|person|namedsheetviews|rdrichvaluewebimage|richvaluerel|featurepropertybag|python)\+xml$/u;
const modelType='application/vnd.openxmlformats-officedocument.model+data';
export const isMsXlsxPartType=(mime:string)=>mime===modelType||mime===customDataPropsType||definedPart.test(mime);
const target=(link:Link)=>itemAt(link.resolvedTarget.split(/[?#]/u,1), 0);
function xmlRoot(entries:Entries,path:string) {
  const tree=processMarkupCompatibility(inspectXlsxPartTree(entries,path),SUPPORTED_XLSX_NAMESPACES);
  return childOoxmlElements(tree,undefined,undefined)[0];
}

// §2.6.66 and §2.6.34 require Xstrings, not GUIDs. Decode once before
// checking uniqueness and length. Empty embeddedDataId means no binding.
function identifier(raw:string|undefined) {
  if(raw===undefined)throw new Error('missing id');
  const id=decodeSpreadsheetText(raw);
  if(id.length>=65536){
    let count=0;
    for(const _ of id)if(++count===65536)throw new Error('id must be shorter than 65536 characters');
  }
  return id;
}
function properties(entries:Entries,path:string) {
  const root=xmlRoot(entries,path);
  if(!root||root.name.namespaceUri!==x14||root.name.localName!=='datastoreItem')throw new Error('expected x14:datastoreItem');
  const storageId=identifier(attr(root,'id'));
  if(extraAttr(root,'id'))throw new Error('unexpected datastoreItem attribute');
  const children=childOoxmlElements(root,undefined,undefined);
  const list=children[0];
  if(nonblank(root)||children.length>1||list&&(list.name.namespaceUri!==x14||list.name.localName!=='extLst'||nonblank(list)||extraAttr(list)))
    throw new Error('expected at most one x14:extLst');
  const exts=list?childOoxmlElements(list,undefined,undefined):[];
  // x14:extLst is typed as x:CT_ExtensionList in §5.4. Keep its extension
  // payload opaque instead of walking it for additional storage identifiers.
  if(exts.some(ext=>ext.name.namespaceUri!==ns.spreadsheetml||ext.name.localName!=='ext'||
    nonblank(ext)||extraAttr(ext,'uri')||childOoxmlElements(ext,undefined,undefined).length!==1))throw new Error('invalid datastoreItem extension list');
  return {storageId,extensionCount:exts.length};
}

export function inspectXlsxCustomData(entries:Entries,model:Model,workbook:string,profile:Profile):XlsxCustomData|undefined {
  const issues:Issue[]=[],items:Item[]=[];
  const byPath=new Map<string,Item>(),byId=new Map<string,Item|undefined>();
  const payloads=new Set<string>(),declared=new Set<string>();
  const type=(part:string)=>ooxmlContentTypeForPart(model.contentTypes,part)?.toLowerCase();
  const issue=(partPath:string,link:Link|undefined,reason:string,connectionId?:number)=>
    issues.push({code:'XLSX_CUSTOM_DATA',partPath,relationshipId:link?.id??'',reason,...(connectionId===undefined?{}:{connectionId})});
  const internal=(owner:string,link:Link,mime:string)=>{
    if(link.targetMode!=='Internal'){issue(owner,link,'expected internal custom data relationship');return}
    const path=target(link);
    if(path!==link.resolvedTarget||!entries.has(path)){issue(owner,link,'invalid or missing custom data target');return}
    if(type(path)!==mime){issue(owner,link,'expected '+mime);return}
    return path;
  };
  const sets=model.relationshipSets;
  const outgoing=new Map(sets.map(set=>[set.sourcePart,set.relationships] as const));
  for(const {sourcePart,relationships} of sets)for(const link of relationships){
    if(link.type===ns.strictRelationshipAttributes+'/customData'||link.type===ns.strictRelationshipAttributes+'/customDataProps')
      issue(sourcePart,link,'custom data requires the MS-XLSX relationship URI');
    if(link.type!==propsRole)continue;
    if(sourcePart!==workbook){issue(sourcePart,link,'customDataProps must originate at the workbook');continue}
    const path=internal(sourcePart,link,customDataPropsType);
    if(!path)continue;
    declared.add(path);
    try{
      const value=properties(entries,path);
      if(byPath.has(path)){issue(path,link,'duplicate customDataProps binding');continue}
      const item:Item={...value,propertiesPart:path,relationshipId:link.id,connectionIds:[]};
      items.push(item);
      byPath.set(path,item);
      // An ambiguous UID must never silently bind the connection to the
      // first payload. Both independent property links remain inspectable.
      if(byId.has(value.storageId)){
        issue(path,link,'duplicate storage id');
        byId.set(value.storageId,undefined);
      }else byId.set(value.storageId,item);
    }catch(error){
      issue(path,link,error instanceof Error?error.message:'invalid custom data properties');
    }
  }
  // The content type of the properties part is unique. application/binary,
  // in contrast, is not sufficient to claim an unrelated opaque add-in file.
  const hasProps=(mime:unknown)=>typeof mime==='string'&&mime.toLowerCase()===customDataPropsType;
  if(Object.values(model.contentTypes.overrides).some(hasProps)||Object.values(model.contentTypes.defaults).some(hasProps)){
    for(const path of entries.keys())if(type(path)===customDataPropsType&&!declared.has(path))
      issue(path,undefined,'missing workbook customDataProps relationship');
  }
  const owners=new Set<string>();
  for(const {sourcePart,relationships} of sets)for(const link of relationships){
    if(link.type!==dataRole)continue;
    const item=byPath.get(sourcePart);
    if(!item){issue(sourcePart,link,'customData must originate at custom data properties');continue}
    const path=internal(sourcePart,link,dataType);
    if(!path)continue;
    if(owners.has(sourcePart)){
      delete item.dataPart;
      delete item.dataRelationshipId;
      issue(sourcePart,link,'multiple customData relationships');continue;
    }
    owners.add(sourcePart);
    item.dataPart=path;
    item.dataRelationshipId=link.id;
    payloads.add(path);
  }
  for(const path of payloads)for(const link of outgoing.get(path)??[]){
    if(link.targetMode!=='Internal')continue;
    const mime=type(target(link));
    if(mime&&(isMsXlsxPartType(mime)||isCustomDataRelationship(link.type)))
      issue(path,link,'binary custom data cannot refer to another MS-XLSX part');
  }
  // §2.2.4.1, §2.4.21 and §2.6.34. Do not match attributes in unrelated
  // vendor blobs, query templates or the later x15:connection vocabulary.
  const sml=profile.spreadsheetml;
  for(const link of outgoing.get(workbook)??[]){
    if(link.type!==profile.documentRelationships+'/connections'||link.targetMode!=='Internal')continue;
    const path=target(link);
    if(!entries.has(path))continue;
    const root=xmlRoot(entries,path);
    if(!root||root.name.namespaceUri!==sml||root.name.localName!=='connections')continue;
    for(const connection of child(root,sml,'connection')){
      const id=Number(attr(connection,'id'));
      for(const list of child(connection,sml,'extLst'))for(const ext of child(list,sml,'ext')){
        for(const reference of child(ext,x14,'connection')){
          const raw=attr(reference,'embeddedDataId');
          if(raw===undefined)continue;
          if(!connectionExtensions.has((attr(ext,'uri')??'').toUpperCase())||Number(attr(connection,'type'))!==5){
            issue(path,link,'embeddedDataId requires a connection extension on type 5',id);continue;
          }
          try{
            const key=identifier(raw);
            if(!key)continue;
            const store=byId.get(key);
            if(!store){issue(path,link,'unresolved embeddedDataId',id);continue}
            if(!store.connectionIds.includes(id))store.connectionIds.push(id);
          }catch{issue(path,link,'invalid embeddedDataId',id)}
        }
      }
    }
  }
  return items.length||issues.length?{items,issues}:undefined;
}

export function validateXlsxCustomData(data:XlsxCustomData|undefined) {
  const issue=data?.issues[0];
  if(issue)throw new Error(issue.partPath+'#'+issue.relationshipId+': '+issue.reason);
}
