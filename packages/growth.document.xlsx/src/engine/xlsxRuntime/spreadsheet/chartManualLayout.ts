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
import { isObject } from '@mokrew/contracts/field-values';
import {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute,ooxmlElement,ooxmlName,setOoxmlAttribute}
  from '@mokrew/document/opc/ooxml/xmlAst';

import type {OoxmlXmlElement as Element} from '@mokrew/document/opc/ooxml/index';
const fields=['layoutTarget','xMode','yMode','wMode','hMode','x','y','w','h'];
const child=(e:Element|undefined,ns:string,field:string)=>e&&firstOoxmlElement(e,ns,field);
const numeric=(field:string)=>field.length===1;
// Number() also accepts JavaScript integer prefixes and non-XML whitespace.
const layoutDouble=/^[ \t\r\n]*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?[ \t\r\n]*$/u;
const valid=(field:string,value:unknown)=>numeric(field)
  ? typeof value==='number' && Number.isFinite(value) && value>=(field==='x'||field==='y'?-1:0) && value<=1
  : field==='layoutTarget' ? value==='inner'||value==='outer' : value==='edge'||value==='factor';

// Old producers could write unbounded doubles. An unrelated edit must
// preserve them. Restrict only explicitly supplied values on new edits.
export function readChartLayout(owner:Element|undefined){
  if(!owner)return;
  const ns=owner.name.namespaceUri;
  const manual=child(child(owner,ns,'layout'),ns,'manualLayout');
  if(!manual)return;
  const result:Record<string,string|number>={};
  const invalid:string[]=[];
  for(const field of fields){
    const entry=child(manual,ns,field);
    if(!entry)continue;
    const val=getOoxmlAttribute(entry,'','val');
    const value=numeric(field)?(val!==undefined&&layoutDouble.test(val)?Number(val):NaN):val??(field==='layoutTarget'?'outer':'factor');
    if(!valid(field,value))invalid.push(field);
    result[field]=typeof value==='number'&&!Number.isFinite(value)?val??'':value;
  }
  return invalid.length?{...result,invalid}:result;
}

export function editChartLayout(owner:Element,change:unknown){
  if(change===undefined)return;
  const {prefix,namespaceUri:ns}=owner.name;
  const create=(name:string)=>ooxmlElement(ooxmlName(prefix,name,ns));
  const layouts=childOoxmlElements(owner,ns,'layout');
  let layout=layouts[0];
  const list=layout?childOoxmlElements(layout,ns,'manualLayout'):[];
  if(layouts.length>1||list.length>1)throw new Error('图表包含重复手工布局，无法确定目标。');
  let manual=list[0];
  if(change===null){
    if(layout&&manual)layout.children=layout.children.filter(n=>n!==manual);
    return;
  }
  if(!isObject(change)||!Object.keys(change).length)
    throw new TypeError('图表手工布局需要坐标、尺寸或定位方式。');
  if(!layout){layout=create('layout');owner.children.unshift(layout)}
  if(!manual){manual=create('manualLayout');layout.children.unshift(manual)}
  for(const [field,value] of Object.entries(change)){
    const index=fields.indexOf(field);
    if(index<0 || value!==null&&!valid(field,value))throw new RangeError('图表手工布局参数无效：'+field);
    const matches=childOoxmlElements(manual,ns,field);
    if(matches.length>1)throw new Error('图表手工布局参数重复：'+field);
    const old=matches[0];
    if(value===null){if(old)manual.children=manual.children.filter(n=>n!==old);continue}
    const node=old??create(field);
    setOoxmlAttribute(node,ooxmlName('','val',''),String(value));
    if(!old){
      const next=manual.children.findIndex(n=>n.kind==='element'&&n.name.namespaceUri===ns&&
        (fields.indexOf(n.name.localName)>index||n.name.localName==='extLst'));
      manual.children.splice(next<0?manual.children.length:next,0,node);
    }
  }
}
