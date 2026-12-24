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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import {crc32} from 'node:zlib';
import {OOXML_NAMESPACE, childOoxmlElements} from '@mokrew/document/opc/ooxml/index';
import {drawingExtension,officeChild} from './wordOfficeFeatures.js';
import {internalDocxTarget} from '../opc/internalTarget.js';
import {isWordSvgImage,isWordSvgResource,wordSvgExtension,wordSvgMime} from '../wordVectorIcon.js';
import type {NativeElement as Node} from '../ast/wordNodes.js';
type Relation={type:string;target:string;targetMode?:string};
type Package={
  hasPart:(path:string)=>boolean;
  partTypes?:ReadonlyMap<string,string>;
  readText:(path:string)=>string|null|undefined;
  pictureBytes?:(path:string)=>Uint8Array|undefined;
};
type Source={
  relationshipId?:string;
  externalTarget?:string;
  partPath?:string;
  mimeType?:string;
  issue?:string;
  width?:number;
  height?:number;
};

const photoExtension='BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B';
export const vectorProperties=(blip:Node)=>drawingExtension(blip,wordSvgExtension,OOXML_NAMESPACE.drawingSvg,'svgBlip');
export const photoProperties=(blip:Node)=>drawingExtension(blip,photoExtension,OOXML_NAMESPACE.drawing2010,'imgProps');
export function iconTheme(name:unknown,color:unknown) {
  if(typeof name==='string'&&/^(?:accent[1-6]|(?:dk|lt)[12]|hlink|folHlink)$/u.test(name)
    &&typeof color==='string'&&/^#[0-9a-f]{6}$/iu.test(color))return {name,color:color.toUpperCase()};
  return undefined;
}

// Only an unmodified RGB → theme-slot substitution belongs to the icon tool.
// Retain arbitrary imported effects and colour transforms on replacement.
export function iconColorChange(blip:Node) {
  const ns=blip.name.namespaceUri;
  const effects=childOoxmlElements(blip,ns,'clrChange');
  if(effects.length!==1||itemAt(effects, 0).attributes.length)return;
  const change=itemAt(effects, 0);
  const ends=childOoxmlElements(change,undefined,undefined);
  if(ends.length!==2)return;
  function value(endpoint:Node,tag:string,kind:string) {
    if(endpoint.name.namespaceUri!==ns||endpoint.name.localName!==tag||endpoint.attributes.length)return;
    const children=childOoxmlElements(endpoint,undefined,undefined),child=children[0];
    if(children.length!==1||!child||child.name.namespaceUri!==ns||child.name.localName!==kind||
        childOoxmlElements(child,undefined,undefined).length||child.attributes.length!==1)return;
    const attr=itemAt(child.attributes, 0);
    if(!attr.name.namespaceUri&&attr.name.localName==='val')return attr.value;
    return undefined;
  }
  const theme=iconTheme(value(itemAt(ends, 1),'clrTo','schemeClr'),'#'+value(itemAt(ends, 0),'clrFrom','srgbClr'));
  if(theme)return {change,theme};
  return undefined;
}
const reference=(node:Node|undefined,kind:string)=>node?.attributes.find(({name})=>name.localName===kind&&
  (name.namespaceUri===OOXML_NAMESPACE.relationshipAttributes||name.namespaceUri===OOXML_NAMESPACE.strictRelationshipAttributes))?.value;

// Validate lengths and checksums without expanding compressed image data.
// A failed preview never hides the associated text, vector, or original.
const pngCache=new WeakMap<Uint8Array,Source>();
function pngInfo(bytes:Uint8Array):Source {
  const cached=pngCache.get(bytes);
  if (cached) return cached;
  const result:Source={issue:'invalid-png'};
  pngCache.set(bytes,result);
  if (bytes.length<45) return result;
  const view=new DataView(bytes.buffer,bytes.byteOffset,bytes.length);
  if (view.getUint32(0)!==0x89504E47||view.getUint32(4)!==0x0D0A1A0A||view.getUint32(8)!==13||
    view.getUint32(12)!==0x49484452||!view.getUint32(16)||!view.getUint32(20)) return result;
  let pixels=false;
  for(let offset=8;offset+12<=bytes.length;){
    const count=view.getUint32(offset),kind=view.getUint32(offset+4),end=offset+count+8;
    if(end+4>bytes.length||crc32(bytes.subarray(offset+4,end))!==view.getUint32(end))return result;
    if(kind===0x49444154&&count) pixels=true;
    if(kind===0x49454E44){
      if(pixels&&!count){
        delete result.issue;
        result.width=view.getUint32(16);
        result.height=view.getUint32(20);
      }
      return result;
    }
    offset=end+4;
  }
  return result;
}

function sourceReference(pkg:Package,relationships:ReadonlyMap<string,Relation>,relationshipId:string|undefined,vector=false):Source {
  const relation=relationshipId&&relationships.get(relationshipId);
  if(!relation)return {...optionalField('relationshipId', relationshipId),issue:'missing-relationship'};
  if(!relation.type.endsWith('/image'))return {relationshipId,issue:'wrong-relationship'};
  const partPath=internalDocxTarget(relation);
  if(!partPath)return {relationshipId,externalTarget:relation.target};
  if(!pkg.hasPart(partPath))return {relationshipId,partPath,issue:'missing-part'};
  const mimeType=pkg.partTypes?.get(partPath)?.split(';')[0]?.trim().toLowerCase();
  const info={relationshipId,partPath,...optionalField('mimeType',mimeType)};
  if(mimeType&&(!mimeType.startsWith('image/')||(vector&&mimeType!==wordSvgMime)))return {...info,issue:'wrong-content-type'};
  return info;
}

function inspectSource(info:Source,pkg:Package,vector=false):Source {
  const {partPath,mimeType}=info;
  if(!partPath||info.issue)return info;
  const bytes=pkg.pictureBytes?.(partPath);
  if(vector||mimeType===wordSvgMime){
    const valid=bytes?isWordSvgResource(bytes):isWordSvgImage(pkg.readText(partPath)??'');
    return valid?info:{...info,issue:'invalid-svg'};
  }
  return rasterInfo(info,bytes);
}

function rasterInfo(info:Source,bytes?:Uint8Array):Source {
  const {mimeType}=info;
  if(bytes&&mimeType==='image/png')return {...info,...pngInfo(bytes)};
  if(bytes&&(!bytes.length||(mimeType==='image/jpeg'&&(bytes.length<4||bytes[0]!==255||bytes[1]!==216))||
      (mimeType==='image/gif'&&(bytes.length<13||bytes[0]!==71||bytes[1]!==73||bytes[2]!==70))))
    return {...info,issue:'invalid-image'};
  return info;
}

// A standalone raster requires no choice between representations. Register
// its relationship during parsing, then inspect bytes only on the first
// request for that image. Each AST snapshot owns its original archive view.
function rasterPicture(preview:Source,resource:string,read:Package['pictureBytes']) {
  let inspected:Readonly<{preview:Readonly<Source>}>|undefined;
  const details=()=>inspected??=Object.freeze({preview:Object.freeze(rasterInfo(preview,preview.partPath ? read?.(preview.partPath) : undefined))});
  return {
    ...optionalField('relationshipId',preview.relationshipId),
    get resourceId(){return details().preview.issue?'':resource},
    get pictureUnavailable(){return details().preview.issue},
    get pictureSources(){return details()},
  };
}

export function pictureSources(blip:Node,pkg:Package,relationships:ReadonlyMap<string,Relation>,addResource:(path:string)=>string) {
  const embed=reference(blip,'embed'),link=reference(blip,'link');
  const extension=vectorProperties(blip),photo=photoProperties(blip);
  const primary=embed||!link?sourceReference(pkg,relationships,embed):undefined;
  if(primary?.partPath&&!primary.issue&&primary.mimeType!==wordSvgMime&&!link&&!extension&&!photo)
    return rasterPicture(primary,addResource(primary.partPath),pkg.pictureBytes);
  const source=(id:string|undefined,vector=false)=>inspectSource(sourceReference(pkg,relationships,id,vector),pkg,vector);
  const preview=primary?inspectSource(primary,pkg):undefined;
  const linked=link?source(link):undefined;
  const vector=extension?source(reference(extension,'embed'),true):undefined;
  const layer=officeChild(photo,OOXML_NAMESPACE.drawing2010,'imgLayer');
  const original=photo?source(reference(layer,'embed')):undefined;
  const effects=layer?(childOoxmlElements(layer,OOXML_NAMESPACE.drawing2010,'imgEffect')).flatMap((effect:Node)=>
    (childOoxmlElements(effect,OOXML_NAMESPACE.drawing2010,undefined)).map((entry:Node)=>entry.name.localName)):undefined;
  const usable=(item?:Source)=>item?.partPath&&!item.issue?item:undefined;
  const raster=usable(preview)??usable(linked),best=usable(vector)??raster;
  if(original?.partPath&&!original.issue)addResource(original.partPath);
  const main=best??preview??linked;
  const details={preview,linked,vector,original,effects,vectorTheme:vector?iconColorChange(blip)?.theme:undefined};
  return {
    resourceId:best?.partPath?addResource(best.partPath):'',
    ...optionalField('relationshipId',main?.relationshipId),
    ...(best===vector&&vector?.partPath?{vectorResourceId:vector.partPath,vectorPartPath:vector.partPath,
      fallbackResourceId:raster?.partPath?addResource(raster.partPath):''}:{}),
    pictureSources:details,
    ...(!best?{pictureUnavailable:main?.issue??'linked-image'}:{}),
  };
}
