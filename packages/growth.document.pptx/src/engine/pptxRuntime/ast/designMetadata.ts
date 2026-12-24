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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';

type Node = {name:{namespaceUri:string;localName:string}};
export type DesignTag=Readonly<{name:string;value:string}>;
export type DesignMetadata=Readonly<{designElement?:boolean; classification?:string;
  editable?:boolean; tags?:readonly DesignTag[]; ambiguous?:boolean}>;
const office='http://schemas.microsoft.com/office/powerpoint/';
const designer=office+'2020/02/main';
const specs={
  designElem:['{386F3935-93C4-4BCD-93E2-E3B085C9AB24}',office+'2015/main'],
  classification:['{1162E1C5-73C7-4A58-AE30-91384D911F3F}',office+'2018/4/main'],
  designPr:['{E7BDC344-281C-4309-B0C6-D0EE65EED2A8}',designer],
  designTagLst:['{E3EDB536-0D56-4F60-86BA-61A60CA02DAB}',designer],
} as const;
const nodes=(owner:Node|undefined,name?:string,uri=owner?.name.namespaceUri):Node[]=>
  owner?childOoxmlElements(owner,uri,name):[];
const attr=(node:Node|undefined,key:string):string|undefined=>getOoxmlAttribute(node,'',key);
const bool=(s:string|undefined)=>s==='true'||s==='1'?true:s==='0'||s==='false'?false:undefined;
function sites(owner:Node|undefined,key:keyof typeof specs) {
  const [uri,ns]=specs[key];
  return nodes(owner,'extLst').flatMap(list=>nodes(list,'ext').filter(ext=>attr(ext,'uri')?.toUpperCase()===uri)
    .flatMap(ext=>nodes(ext,key,ns)));
}
function tags(list:Node|undefined) {
  return list && Object.freeze(nodes(list,'designTag',designer).flatMap(node=>{
    const name=attr(node,'name'),value=attr(node,'val');
    return name===undefined || value===undefined ? [] : [Object.freeze({name,value})];
  }));
}
export function designSlideTags(declaration:Node|undefined) {
  const [list,extra]=sites(declaration,'designTagLst');
  return extra?undefined:tags(list);
}
// These are the exact nodes handled by the design metadata reader and
// writer. Nested vendor payloads still need independent preservation.
export function ownedDesignMetadata(owner:Node, slide:boolean) {
  if (slide) {
    const [list,extra]=sites(owner,'designTagLst');
    return !list || extra ? [] : [list,...nodes(list,'designTag',designer)];
  }
  const {element,classification,properties,list,items,ambiguous}=drawingDesignSites(owner);
  return ambiguous ? [] : [element,classification,properties,list,...items,...nodes(properties,'extLst',designer)];
}
export const slideDesignTagUri=specs.designTagLst[0];
export function drawingDesignSites(shape:Node) {
  const nv=nodes(shape).find(n=>/^nv(?:Sp|GrpSp|GraphicFrame|Pic|CxnSp)Pr$/u.test(n.name.localName));
  const owner=nodes(nv,'nvPr')[0];
  const [element,elementExtra]=sites(owner,'designElem');
  const [classification,classExtra]=sites(owner,'classification');
  const [properties,propertiesExtra]=sites(owner,'designPr');
  const [list,listExtra]=nodes(properties,'designTagLst',designer);
  const ambiguous=!!(elementExtra||classExtra||propertiesExtra||listExtra);
  return {element,classification,properties,list,items:nodes(list,'designTag',designer),ambiguous};
}
export function drawingDesign(shape:Node):DesignMetadata|undefined {
  const {element,properties,classification,list,ambiguous}=drawingDesignSites(shape);
  if (!element&&!properties&&!classification) return;
  return Object.freeze({
    ...(element?{...optionalField('designElement', bool(attr(element,'val')))}:{}),
    ...(classification?{...optionalField('classification', attr(classification,'val'))}:{}),
    ...(properties?{...optionalField('editable', bool(attr(properties,'edtDesignElem')??'false'))}:{}),
    ...(list?{...optionalField('tags', tags(list))}:{}),...(ambiguous?{ambiguous:true}:{})
  });
}
export function setDrawingDesign(source:DesignMetadata|undefined,command: Pick<import('../presentationTypes.js').PresentationEdit, 'designElement' | 'editable' | 'tagName' | 'tagValue'>) {
  if (!source || source.ambiguous) throw new Error('Missing or ambiguous PPTX design metadata');
  if ('classification' in command && command.classification!==undefined) throw new TypeError('Cannot infer PPTX classification');
  const patch:{designElement?:boolean;editable?:boolean;tags?:readonly DesignTag[]}={};
  for (const key of ['designElement','editable'] as const) if (command[key]!==undefined) {
    const value=command[key];
    if(typeof value!=='boolean' || source[key]===undefined) throw new TypeError('Invalid PPTX design setting');
    if(value!==source[key]) patch[key]=value;
  }
  if (command.tagName!==undefined || command.tagValue!==undefined) {
    const {tagName,tagValue}=command;
    if(typeof tagName!=='string'||!tagName||typeof tagValue!=='string'||tagValue.length>32767 ||
      /[\u0000-\u0008\u000B\u000C\u000E-\u001F]/u.test(tagValue)) throw new TypeError('Invalid PPTX design tag');
    const current=source.tags?.filter(tag=>tag.name===tagName);
    if(current?.length!==1) throw new TypeError('Missing or ambiguous PPTX design tag');
    if(source.tags && current[0]?.value!==tagValue) patch.tags=Object.freeze(source.tags.map(item=>
      item.name===tagName ? Object.freeze({name:tagName,value:tagValue}) : item));
  }
  if(!Object.keys(patch).length) return;
  return Object.freeze({...source,...patch});
}
