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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { XmlElement } from './xmlMappedFields.js';

const families = [
  {
    kind:'slicer', ns:'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
    styles:'{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}', dxfs:'{46F421CA-312F-682F-3DD2-61675219B42D}',
    defaultKey:'defaultSlicerStyle',
    types:new Set(['unselectedItemWithData','selectedItemWithData','unselectedItemWithNoData','selectedItemWithNoData',
      'hoveredUnselectedItemWithData','hoveredSelectedItemWithData','hoveredUnselectedItemWithNoData','hoveredSelectedItemWithNoData']),
  },{
    kind:'timeline', ns:'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main',
    styles:'{9260A510-F301-46A8-8635-F512D64BE5F5}', dxfs:'{A0A4C193-F2C1-4FCB-8827-314CF55A85BB}',
    defaultKey:'defaultTimelineStyle',
    types:new Set(['selectionLabel','timeLevel','periodLabel1','periodLabel2','selectedTimeBlock',
      'unselectedTimeBlock','selectedTimeBlockSpace']),
  },
] as const;

const kids=(node:XmlElement):XmlElement[]=>childOoxmlElements(node,undefined,undefined);
const attr=(node:XmlElement,key:string):string|undefined=>getOoxmlAttribute(node,'',key);
function fail(why:string):never { throw new Error('Invalid XLSX control style: '+why); }
function content(node:XmlElement, ...keys:string[]) {
  if (node.attributes.some(({name:n})=>n.namespaceUri!==OOXML_NAMESPACE.xmlns &&
    (n.namespaceUri || !keys.includes(n.localName))) ||
    node.children.some(n=>(n.kind==='text'||n.kind==='cdata') && n.value.trim()))
    fail(node.name.localName+' content');
}
function text(node:XmlElement,key:string):string {
  const name=attr(node,key);
  if(!name || Array.from(name).length>255)fail(key+' length');
  return name;
}
function unsigned(word:string,key:string) {
  if(!/^\+?[0-9]+$/u.test(word.trim()) || Number(word)>0xffffffff)fail(key);
  return Number(word);
}
function children(node:XmlElement, ns:string, key:string) {
  const result=kids(node);
  if(result.some(c=>c.name.namespaceUri!==ns || c.name.localName!==key))fail('expected '+key);
  return result;
}
const formatFields=['font','numFmt','fill','alignment','border','protection','extLst'];
function validateFormat(node:XmlElement,main:string) {
  content(node);
  let last=-1;
  for(const child of kids(node)) {
    const index=formatFields.indexOf(child.name.localName);
    if(child.name.namespaceUri!==main || index<=last)fail('dxf child '+child.name.localName);
    last=index;
  }
}

type BaseStyle={name:string;pivot:boolean;table:boolean};
type ParseFormat=(node:XmlElement,ns:string)=>Record<string,unknown>;

// [MS-XLSX] §§2.2.4.9, 2.4.23–24, 2.4.54–55. There are three dxf
// index spaces. Never fall back to the worksheet's dxfs or the other family.
export function readControlStyles(list:XmlElement|undefined, main:string, base:readonly BaseStyle[], parse:ParseFormat){
  if(!list)return [];
  const ext:XmlElement[]=childOoxmlElements(list,main,'ext');
  return families.flatMap(({kind,ns,styles,dxfs,defaultKey,types})=>{
    const tag=kind+'Style';
    function payload(key:string,id:string){
      let found:XmlElement|undefined;
      for(const item of ext){
        const own=attr(item,'uri')?.toUpperCase()===id;
        const values:XmlElement[]=childOoxmlElements(item,ns,key);
        if(!own && !values.length)continue;
        if(!own || found || values.length!==1 || kids(item).length!==1)fail(kind+' '+key+' extension or URI');
        found=values[0];
      }
      return found;
    }
    const definitions=payload(tag+'s',styles), formats=payload('dxfs',dxfs);
    if(!definitions&&!formats)return [];
    if(formats)content(formats,'count');
    const records=formats?children(formats,main,'dxf'):[];
    const count=formats && attr(formats,'count');
    if(count!==undefined && unsigned(count,'dxfs count')!==records.length)fail(kind+' dxfs count');
    const differentialFormats=Object.freeze(records.map((node,index)=>{
      validateFormat(node,main);
      return Object.freeze({index,...parse(node,main)});
    }));
    if(definitions)content(definitions,defaultKey);
    const defaultStyle=definitions && text(definitions,defaultKey);
    const names=new Set<string>();
    const values=definitions?children(definitions,ns,tag):[];
    const byName=new Map<string,BaseStyle|undefined>();
    if(values.length)for(const style of base)byName.set(style.name,byName.has(style.name)?undefined:style);
    const custom=values.map(node=>{
      content(node,'name');
      const name=text(node,'name');
      if(names.has(name))fail('duplicate '+tag+' name');
      names.add(name);
      const match=byName.get(name);
      if(!match || match.pivot || match.table)fail('missing or incompatible tableStyle');
      const groups=children(node,ns,tag+'Elements');
      if(groups.length>1)fail('duplicate '+tag+'Elements');
      if(groups[0])content(groups[0]);
      const elements=groups[0]?children(groups[0],ns,tag+'Element'):[];
      if(groups.length && !elements.length)fail('empty '+tag+'Elements');
      const seen=new Set<string>();
      const items=elements.map(element=>{
        content(element,'type','dxfId');
        const type=attr(element,'type');
        if(!type || !types.has(type) || seen.has(type) || kids(element).length)fail(tag+'Element type');
        seen.add(type);
        const word=attr(element,'dxfId');
        if(word===undefined)return Object.freeze({type});
        const dxfId=unsigned(word,'dxfId');
        if(dxfId>=records.length)fail(kind+' dxfId out of bounds');
        return Object.freeze({type,dxfId});
      });
      return Object.freeze({name,elements:Object.freeze(items)});
    });
    return [Object.freeze({kind,defaultStyle,styles:Object.freeze(custom),differentialFormats})];
  });
}

export function* controlStyleRows(model:{partPath?:string;controlStyles?:Readonly<ReturnType<typeof readControlStyles>>}|undefined) {

  for(const group of model?.controlStyles??[]){
    const common={family:group.kind,partPath:model?.partPath,readOnly:true};
    yield {...common,kind:'control-styles',defaultStyle:group.defaultStyle,
      styleCount:group.styles.length,formatCount:group.differentialFormats.length};
    for(const style of group.styles)yield {...common,kind:'control-style',...style};
    for(const format of group.differentialFormats)yield {...common,kind:'control-format',...format};
  }
}
