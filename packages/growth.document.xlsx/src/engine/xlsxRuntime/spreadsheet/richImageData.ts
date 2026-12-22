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
  return (childOoxmlElements(root, undefined, undefined) as Element[]).filter((element:Element)=>{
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
        const key=child.name.localName as typeof order[number];
        const current=order.indexOf(key);
        if(current<=prior)throw new Error('XLSX unexpected web image field '+key);
        prior=current;
        const relation=resolve(child as Element);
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
        } else {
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
      if(entry.key.startsWith('_rvRel') && (entry.valueType!=='integer'||!local[entry.value as number]))
        throw new Error('XLSX rich value relationship index is invalid: '+entry.key);
    }
    if(value.type!=='_localImage' && value.type!=='_webimage')return value;
    const fields=new Map(value.entries.map(field=>[field.key,field]));
    function read<T>(key:string,kind:string) {
      const field=fields.get(key);
      if(field && field.valueType!==kind)throw new Error('XLSX invalid rich image field type '+key);
      return field?.value as T|undefined;
    }
    const alt=read<string>('Text','string');
    const origin=read<number>('CalcOrigin','integer');
    if(value.type==='_localImage'){
      const index=read<number>('_rvRel:LocalImageIdentifier','integer');
      if(index===undefined)throw new Error('XLSX missing rich local image identifier');
      const picture=local[index]?.picture;
      if(!picture){
        // Still allow unrelated, well-formed media to be previewed on open.
        issues.push('XLSX invalid local image target for rich value '+value.index);
        return value;
      }
      return Object.freeze({...value,localImage:Object.freeze({...picture,...(alt?{alt}:{})})});
    }
    const id=read<number>('WebImageIdentifier','integer');
    const slot=id===undefined?undefined:web[id];
    if(!slot)throw new Error('XLSX invalid web image identifier');
    const sizing=read<number>('ImageSizing','integer');
    if(sizing!==undefined && (sizing<0||sizing>3))throw new Error('XLSX invalid web image sizing mode');
    read('Attribution','supportingPropertyBagReference');
    const webImage:RichWebImage=Object.freeze({...slot,alt,sizing,origin,
      computed:read<boolean>('ComputedImage','boolean'),
      height:read<number>('ImageHeight','number'),width:read<number>('ImageWidth','number')});
    return Object.freeze({...value,webImage});
  }
  return {slots,webSlots,bind,issues};
}
