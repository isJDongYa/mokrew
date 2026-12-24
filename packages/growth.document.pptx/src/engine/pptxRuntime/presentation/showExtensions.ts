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
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, getOoxmlAttribute, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { parsePptxUniversalTimeOffset } from '../ast/nativeTime.js';
import { parsePptxCoordinate } from './coordinates.js';
import { parsePptxColorNode } from './drawingModel.js';

const attr=(node:OoxmlXmlElement|undefined,key:string):string|undefined=>getOoxmlAttribute(node,'',key);
const children=(node?:OoxmlXmlElement,ns?:string,key?:string):OoxmlXmlElement[]=>node?childOoxmlElements(node,ns,key):[];
const declare=(prefix:string,uri:string)=>({name:ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),value:uri});
const p14=OOXML_NAMESPACE.powerpoint2010;
const settings={
  showBrowseStatus:{uri:'{F99C55AA-B7CB-42B0-86F8-08522FDF87E8}',node:'browseMode',field:'showStatus'},
  showMediaControls:{uri:'{2FDB2607-1784-4EEB-B798-7EB5836EED8A}',node:'showMediaCtrls',field:'val'},
  laserColor:{uri:'{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}',node:'laserClr',field:''},
} as const;
type Setting=keyof typeof settings;
export type ShowExtensionValues={showBrowseStatus?:boolean; showMediaControls?:boolean; laserColor?:string};
type Values = ShowExtensionValues;
const keys = ['showBrowseStatus', 'showMediaControls', 'laserColor'] as const satisfies readonly Setting[];
function locate(owner:OoxmlXmlElement,uri:string,node:string) {
  const p=owner.name.namespaceUri;
  const lists=children(owner,p,'extLst');
  const slots=lists.flatMap(list=>children(list,p,'ext')).filter(e=>attr(e,'uri')?.toUpperCase()===uri);
  const marks=slots.flatMap(ext=>children(ext,p14,node));
  return {list:lists[0],ext:slots[0],mark:marks[0],conflict:lists.length>1 || slots.length>1 || slots.length===1 && marks.length!==1};
}

export function readShowExtensions(show:OoxmlXmlElement,theme:Parameters<typeof parsePptxColorNode>[1]) {
  const values:Values={};
  for(const key of keys){
    const {uri,node,field}=settings[key];
    const {mark,conflict}=locate(show,uri,node);
    if (!mark || conflict) continue;
    if (key==='laserColor') {
      const paint=children(mark).find(e=>[OOXML_NAMESPACE.drawingml,OOXML_NAMESPACE.strictDrawingml].some(uri => uri === e.name.namespaceUri));
      const {color}=parsePptxColorNode(paint,theme);
      if (typeof color==='string' && /^#[0-9a-f]{6}$/iu.test(color)) values.laserColor=color.toUpperCase();
    } else {
      const value=attr(mark,field) ?? (key==='showBrowseStatus'?'true':undefined);
      if (value!==undefined && ['true','false','0','1'].includes(value)) values[key]=value==='true'||value==='1';
    }
  }
  return values;
}

export function editShowExtensions(previous:Values,command:Record<string,unknown>){
  const changes:Setting[]=[],values:Values={};
  for(const key of keys){
    const v=command[key]===undefined?previous[key]:command[key];
    if (v!=null) {
      if (key==='laserColor') {
        if (typeof v!=='string'||!/^#[0-9a-f]{6}$/iu.test(v)) throw new TypeError('PPTX laser color must be #RRGGBB');
        values.laserColor=v.toUpperCase();
      } else {
        if(typeof v!=='boolean')throw new TypeError('Invalid PPTX show option '+key);
        values[key]=v;
      }
    }
    if (values[key]!==previous[key]) changes.push(key);
  }
  return {values,changes};
}

export function writeShowExtensions(show:OoxmlXmlElement,drawing:string,values:Values,dirty:readonly string[]){
  const p=show.name.namespaceUri;
  for(const key of keys){
    if (!dirty.includes(key))continue;
    const {uri,node,field}=settings[key];
    const slot=locate(show,uri,node);
    if (slot.conflict) throw new Error('Ambiguous PPTX show extension '+key);
    const value=values[key];
    if (value===undefined){
      if (!slot.ext || !slot.mark || !slot.list) continue;
      slot.ext.children=slot.ext.children.filter(c=>c!==slot.mark);
      if (!children(slot.ext).length) slot.list.children=slot.list.children.filter(c=>c!==slot.ext);
      if (!children(slot.list).length && !slot.list.attributes.length) show.children=show.children.filter(c=>c!==slot.list);
      continue;
    }
    const list=slot.list??ooxmlElement(ooxmlName(show.name.prefix,'extLst',p));
    const ext=slot.ext??ooxmlElement(ooxmlName(list.name.prefix,'ext',p),[{name:ooxmlName('','uri',''),value:uri}]);
    const mark=slot.mark??ooxmlElement(ooxmlName('p14',node,p14),[declare('p14',p14)]);
    if (key==='laserColor'){
      const color=ooxmlElement(ooxmlName('a','srgbClr',drawing),[declare('a',drawing),
        {name:ooxmlName('','val',''),value:String(value).slice(1)}]);
      const prior=children(mark).filter(item=>item.name.namespaceUri===drawing);
      mark.children=[color,...mark.children.filter(child=>child.kind!=='element'||!prior.includes(child))];
    } else setOoxmlAttribute(mark,ooxmlName('',field,''),value?'1':'0');
    if (!slot.mark)ext.children.push(mark);
    if (!slot.ext)list.children.push(ext);
    if (!slot.list)show.children.push(list);
  }
}

// Slide events use page-relative time. Trace points instead store the delay
// since the preceding point, including the delay before the first point.
export function readSlideShowRecording(slide:OoxmlXmlElement) {
  const traces=locate(slide,'{3A86A75C-4F4B-4683-9AE1-C65F6400EC91}','laserTraceLst');
  const records=locate(slide,'{E180D4A7-C9FB-4DFB-919C-405C955672EB}','showEvtLst');
  if(!traces.mark && !records.mark)return {};
  let timeMs:number|undefined=0;
  const points=children(traces.mark,p14,'tracePtLst').flatMap((line,trace)=>{
    const list=children(line,p14,'tracePt');
    return list.map((point,index)=>{
      const delayMs=parsePptxUniversalTimeOffset(attr(point,'t'));
      timeMs=timeMs!==undefined&&delayMs!==undefined?timeMs+delayMs:undefined;
      return Object.freeze({trace,index,last:index===list.length-1,timeMs,delayMs,
        x:parsePptxCoordinate(attr(point,'x')),y:parsePptxCoordinate(attr(point,'y'))});
    });
  });
  const events=children(records.mark,p14).map(event=>Object.freeze({
    kind:event.name.localName,shapeId:attr(event,'objId'),timeMs:parsePptxUniversalTimeOffset(attr(event,'time')),
    ...(attr(event,'type')?{trigger:attr(event,'type')}:{}),
    ...(attr(event,'seek')?{seekMs:parsePptxUniversalTimeOffset(attr(event,'seek'))}:{}),
  }));
  return {showRecording:Object.freeze({points:Object.freeze(points),events:Object.freeze(events),
    ...(traces.conflict||records.conflict?{ambiguous:true}:{})})};
}
