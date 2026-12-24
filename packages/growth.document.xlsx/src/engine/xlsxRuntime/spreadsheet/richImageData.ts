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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { ooxmlContentTypeForPart, type parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { xlsxImageIssue } from './mediaResources.js';
import type { XmlElement as Element } from './xmlMappedFields.js';

export const webImageRelationship = 'http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage';
export const webImageContent = 'application/vnd.ms-excel.rdrichvaluewebimage+xml';
export const webImageNamespace = 'http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage';

type Relation = {id:string;resolvedTarget:string;type:string;target:string;targetMode:string};
type Model = {contentTypes:ReturnType<typeof parseOoxmlPackageModel>['contentTypes'];
  relationshipSets:readonly {sourcePart:string;relationships:readonly Relation[]}[]};
type Profile = { relationshipAttributes:string; documentRelationships:string };
type Field = {key:string;valueType:string;value:unknown};
type RecordValue = {index:number;type:string;entries:readonly Field[]};
type Picture = {relationshipId:string;partPath:string;contentType:string;alt?:string};
type Link = {relationshipId:string;target:string};
type ImageSlot = {index:number;relationshipId:string;picture?:Picture};
type WebSlot = {index:number;address:Link;moreImagesAddress?:Link;cache?:Picture;externalBlip?:Link};
export type RichWebImage = WebSlot & {
  alt?:string; sizing?:number; height?:number; width?:number; computed?:boolean; origin?:number;
};

// §2.6.216–218 and §2.6.241–242. The XML position, not a relationship
// suffix or the order of entries in a .rels file, is the value's identifier.
function records(root:Element,name:string) {
  let ended=false;
  return (childOoxmlElements(root, undefined, undefined)).filter((element:Element)=>{
    if(element.name.namespaceUri!==root.name.namespaceUri)return false;
    if(!ended && element.name.localName==='extLst'){ended=true;return false}
    if(ended || element.name.localName!==name)
      throw new Error('XLSX invalid rich image collection order: '+element.name.localName);
    return true;
  });
}

export function richImageReader(entries:ReadonlyMap<string,Uint8Array>,model:Model,profile:Profile) {
  const issues:string[]=[];
  function resolveAt(source:string) {
    const set=model.relationshipSets.find(item=>item.sourcePart===source);
    const byId=new Map(set?.relationships.map(item=>[item.id,item]));
    return (node:Element)=>{
      // The extension schemas (§§5.28 and 5.35) import orel.xsd even in a
      // Strict package. Only the relationship *types* follow the package family.
      const extensionId=getOoxmlAttribute(node,ns.relationshipAttributes,'id');
      const familyId=getOoxmlAttribute(node,profile.relationshipAttributes,'id');
      if(extensionId!==undefined && familyId!==undefined && extensionId!==familyId)
        throw new Error('XLSX conflicting rich image relationship identifiers');
      const id=extensionId??familyId;
      const relation=id && byId.get(id);
      if(!relation)throw new Error('XLSX missing rich image relationship '+source+'#'+(id??''));
      return relation;
    };
  }
  function internalImage(relation:Relation) {
    const partPath=relation.resolvedTarget;
    if(relation.targetMode!=='Internal' || relation.type!==profile.documentRelationships+'/image')
      return undefined;
    const contentType=ooxmlContentTypeForPart(model.contentTypes,partPath)?.toLowerCase();
    if(!contentType?.startsWith('image/') || !entries.has(partPath))return undefined;
    return Object.freeze({relationshipId:relation.id,partPath,contentType});
  }

  function slots(root:Element,source:string):ImageSlot[] {
    const resolve=resolveAt(source);
    return (records(root,'rel')).map((element:Element,index:number)=>{
      const relation=resolve(element);
      const picture=internalImage(relation);
      return Object.freeze({index,relationshipId:relation.id,...(picture && {picture})});
    });
  }
  function webSlots(root:Element,source:string):WebSlot[] {
    const resolve=resolveAt(source);
    return (records(root,'webImageSrd')).map((element:Element,index:number)=>{
      const record:Partial<WebSlot>={index};
      const order=['address','moreImagesAddress','blip'] as const;
      let prior=-1;
      for(const child of childOoxmlElements(element,webImageNamespace,undefined)){
        const key=child.name.localName;
        const current=order.findIndex(name=>name===key);
        if(current<=prior)throw new Error('XLSX unexpected web image field '+key);
        prior=current;
        const relation=resolve(child);
        const link=Object.freeze({relationshipId:relation.id,target:relation.target});
        if(key==='blip'){
          if(relation.type!==profile.documentRelationships+'/image')
            throw new Error('XLSX invalid web image blip relationship');
          if(relation.targetMode==='External')record.externalBlip=link;
          else {
            const cache=internalImage(relation);
            if(!cache)throw new Error('XLSX invalid web image cache');
            const issue=xlsxImageIssue(entries.get(cache.partPath),cache.contentType);
            if(issue==='invalid-image-data')throw new Error('XLSX invalid web image data');
            if(!issue)record.cache=cache;
          }
        } else if(key==='address'||key==='moreImagesAddress'){
          if(relation.targetMode!=='External' || relation.type!==profile.documentRelationships+'/hyperlink')
            throw new Error('XLSX invalid web image hyperlink '+key);
          record[key]=link;
        }
      }
      if(!record.address)throw new Error('XLSX web image address is required');
      return Object.freeze({...record,index,address:record.address});
    });
  }

  function bind<T extends RecordValue>(value:T,local:ImageSlot[],web:WebSlot[]) {
    for(const entry of value.entries){
      if(entry.key.startsWith('_rvRel') && (entry.valueType!=='integer'||typeof entry.value!=='number'||!local[entry.value]))
        throw new Error('XLSX rich value relationship index is invalid: '+entry.key);
    }
    if(value.type!=='_localImage' && value.type!=='_webimage')return value;
    const fields=new Map(value.entries.map(field=>[field.key,field]));
    function read(key:string,kind:'string'):string|undefined;
    function read(key:string,kind:'integer'|'number'):number|undefined;
    function read(key:string,kind:'boolean'):boolean|undefined;
    function read(key:string,kind:'integer'|'number'|'boolean'|'string') {
      const field=fields.get(key);
      if(!field)return;
      const value=field.value;
      if(field.valueType===kind){
        if(kind==='boolean' && typeof value==='boolean')return value;
        if(kind==='string' && typeof value==='string')return value;
        if((kind==='integer'||kind==='number') && typeof value==='number')return value;
      }
      throw new Error('XLSX invalid rich image field type '+key);
    }
    const alt=read('Text','string');
    const origin=read('CalcOrigin','integer');
    if(value.type==='_localImage'){
      const index=read('_rvRel:LocalImageIdentifier','integer');
      if(index===undefined)throw new Error('XLSX missing rich local image identifier');
      const picture=local[index]?.picture;
      if(!picture){
        // Still allow unrelated, well-formed media to be previewed on open.
        issues.push('XLSX invalid local image target for rich value '+value.index);
        return value;
      }
      return Object.freeze({...value,localImage:Object.freeze({...picture,...(alt?{alt}:{})})});
    }
    const id=read('WebImageIdentifier','integer');
    const slot=id===undefined?undefined:web[id];
    if(!slot)throw new Error('XLSX invalid web image identifier');
    const sizing=read('ImageSizing','integer');
    if(sizing!==undefined && (sizing<0||sizing>3))throw new Error('XLSX invalid web image sizing mode');
    const attribution=fields.get('Attribution');
    if(attribution && attribution.valueType!=='supportingPropertyBagReference')
      throw new Error('XLSX invalid rich image field type Attribution');
    const webImage:RichWebImage=Object.freeze(omitUndefined({...slot,...optionalField('alt', alt),...optionalField('sizing', sizing),origin,
      computed:read('ComputedImage','boolean'),
      height:read('ImageHeight','number'),width:read('ImageWidth','number')}));
    return Object.freeze({...value,webImage});
  }
  return {slots,webSlots,bind,issues};
}
