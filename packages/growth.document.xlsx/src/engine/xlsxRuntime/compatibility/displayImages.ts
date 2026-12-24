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
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import {parseXlsxFormula} from '@mokrew/document/xlsx/formula-language';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {ooxmlContentTypeForPart} from '@mokrew/document/opc/ooxml/packageModel';
import {childOoxmlElements, getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import type {XmlElement} from '../spreadsheet/xmlMappedFields.js';

// The name, not picture order,
// numeric shape id, cached text or a guessed path, identifies a picture.
export const cellImageRelationship='http://www.wps.cn/officeDocument/2020/cellImage';
export const cellImageNamespace='http://www.wps.cn/officeDocument/2017/etCustomData';
export const cellImageMime='application/vnd.wps-officedocument.cellimage+xml';
type Link={id:string;type:string;targetMode:string;resolvedTarget?:string};
type Graph={contentTypes:OoxmlContentTypesModel;relationshipSets:readonly {sourcePart:string;relationships:readonly Link[]}[]};
type Tree={children:unknown[]};
type Profile={drawingml:string;relationshipAttributes:string;documentRelationships:string};
export type EmbeddedPicture={partPath:string;relationshipId:string;contentType:string;alt?:string};
type Problem='catalog'|'ambiguous-id'|'missing-id'|'media'|'mode'|'expression';
type Picture=EmbeddedPicture & {imageId:string;catalogPart:string};
type Catalog={partPath?:string;byName:ReadonlyMap<string,Picture|Problem>};
export type DisplayImageBinding={imageId?:string;mode?:number;derived?:boolean;picture?:Picture;issue?:Problem};

const nodes=(parent:Tree|undefined,uri:string,name:string):XmlElement[]=>
  parent ? childOoxmlElements(parent,uri,name) : [];
function one(parent:Tree|undefined,uri:string,name:string){
  const children=nodes(parent,uri,name);
  return children.length===1 ? children[0] : undefined;
}
export function displayImageNodes(record:XmlElement,profile:Profile){
  const xdr=profile.drawingml===ns.strictDrawingml ? ns.strictSpreadsheetDrawing : ns.spreadsheetDrawing;
  const pic=one(record,xdr,'pic');
  const info=one(one(pic,xdr,'nvPicPr'),xdr,'cNvPr');
  const blip=one(one(pic,xdr,'blipFill'),profile.drawingml,'blip');
  return {info,blip,name:getOoxmlAttribute(info,'','name')};
}

export function readDisplayImages(entries:Pick<ReadonlyMap<string,Uint8Array>,'has'>, graph:Graph,
    relationships:readonly Link[],profile:Profile,read:(part:string)=>Tree):Catalog|undefined{
  const owners=relationships.filter(r=>r.type===cellImageRelationship);
  if(!owners.length)return;
  const byName=new Map<string,Picture|Problem>();
  const owner=itemAt(owners, 0);
  const path=owner.resolvedTarget;
  if(owners.length!==1||owner.targetMode!=='Internal'||!path||!entries.has(path)
    ||ooxmlContentTypeForPart(graph.contentTypes,path)!==cellImageMime)return {byName};
  const root=one(read(path),cellImageNamespace,'cellImages');
  if(!root)return {byName};
  const links=graph.relationshipSets.find(group=>group.sourcePart===path)?.relationships??[];
  const images=new Map(links.map(link=>[link.id,link]));
  for(const record of nodes(root,cellImageNamespace,'cellImage')){
    const {info,blip,name}=displayImageNodes(record,profile);
    if(!name)continue;
    if(byName.has(name)){byName.set(name,'ambiguous-id');continue;}
    const relationshipId=getOoxmlAttribute(blip,profile.relationshipAttributes,'embed');
    const rel=relationshipId ? images.get(relationshipId) : undefined;
    const partPath=rel?.resolvedTarget;
    const contentType=partPath&&ooxmlContentTypeForPart(graph.contentTypes,partPath);
    if(!relationshipId||!partPath||!entries.has(partPath)||rel?.type!==profile.documentRelationships+'/image'
      ||rel.targetMode!=='Internal'||!contentType||!/^image\/(?:png|jpeg|gif|bmp|webp)$/iu.test(contentType)){
      byName.set(name,'media');
      continue;
    }
    const alt=getOoxmlAttribute(info,'','descr')??'';
    byName.set(name,Object.freeze({imageId:name,catalogPart:path,partPath,contentType,relationshipId,alt}));
  }
  return Object.freeze({partPath:path,byName});
}

export function displayImageBinding(catalog:Catalog|undefined,formula?:{kind:string;text?:string}):DisplayImageBinding|undefined{
  if(formula?.kind!=='normal'||!formula.text||!/\bDISPIMG\s*\(/iu.test(formula.text))return;
  let call: ReturnType<typeof parseXlsxFormula>;
  try{call=parseXlsxFormula(formula.text);}catch{return;}
  if(call.kind!=='call'||call.name!=='DISPIMG'||call.namespace&&!/^_xlfn\.$/iu.test(call.namespace))return;
  const [key,mode]=call.arguments;
  if(key?.kind!=='text'||!key.value)return {issue:'expression'};
  const imageId=key.value;
  if(call.arguments.length!==2||mode?.kind!=='number'||(mode.value!==1 && mode.value!==0))return {imageId,issue:'mode'};
  const target=catalog?.partPath ? catalog.byName.get(imageId)??'missing-id' : 'catalog';
  return Object.freeze({imageId,mode:mode.value,...(typeof target==='string'?{issue:target}:{picture:target})});
}

// External treats a bound image as text in formula expressions and only draws
// a thumbnail for a resolved formula result. Plain string cells stay text.
export function displayImageValue(binding:DisplayImageBinding) {
  if (!binding.imageId) throw new Error('Missing XLSX display image ID');
  return `=DISPIMG("${binding.imageId.replaceAll('"','""')}",${binding.mode})`;
}

export function calculatedDisplayImage(catalog:Catalog|undefined, result?:{kind:string;value?:unknown}):DisplayImageBinding|undefined {
  if(!catalog?.partPath || result?.kind!=='text' || typeof result.value!=='string' || !result.value.startsWith('=DISPIMG('))return;
  const binding=displayImageBinding(catalog,{kind:'normal',text:result.value.slice(1)});
  if(binding?.picture && result.value===displayImageValue(binding))return Object.freeze({...binding,derived:true});
  return undefined;
}

export function displayImagePreview(binding:DisplayImageBinding) {
  const p=binding.picture;
  if (!p) throw new Error('Missing XLSX display image resource');
  return {resourceId:p.partPath,partPath:p.partPath,relationshipId:p.relationshipId,alt:p.alt??'',...optionalField('displayMode', binding.mode)};
}
