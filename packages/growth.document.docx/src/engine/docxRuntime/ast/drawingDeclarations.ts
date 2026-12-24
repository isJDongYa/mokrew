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
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import type {DocxXmlPart} from './xmlPart.js';
import {docxSharedValue} from './sharedValues.js';

type Name={qualifiedName:string;localName:string;namespaceUri:string};
type Node={name?:Name;value?:string;attributes?:readonly {name:Name;value:string}[];children?:readonly Node[]};
type Family='strict'|'transitional';
type Constraint={path:string;type:string;field:string;raw?:string;effective?:string;state:'authored'|'default'|'missing'|'invalid'};
type Check=(value:string)=>boolean;
const xsi='http://www.w3.org/2001/XMLSchema-instance';
const oneOf=(tokens:string):Check=>{
  const options=new Set(tokens.split(' '));
  return value=>options.has(value.trim());
};
const integer=(min:bigint,max:bigint):Check=>raw=>{
  const value=raw.trim();
  if(!/^[+-]?\d+$/u.test(value))return false;
  if(value.replace(/^[+-]?0*/u,'').length>19)return false;
  const number=BigInt(value);
  return number>=min&&number<=max;
};
const int=integer(-2147483648n,2147483647n);
const long=integer(-9223372036854775808n,9223372036854775807n);
const bool=oneOf('true false 1 0');
const text:Check=()=>true;
const chartSteps=oneOf('category ptInCategory series ptInSeries allPts gridLegend');
const diagramSteps=oneOf('sp bg');
const globals=new Map([['videoFile','CT_VideoFile'],['themeManager','CT_EmptyElement'],['tblStyleLst','CT_TableStyleList']]);
const branches=new Map<string,Record<string,string>>([
  ['CT_AnimationElementChoice',{chart:'CT_AnimationChartElement',dgm:'CT_AnimationDgmElement'}],
  ['CT_AnimationGraphicalObjectBuildProperties',{bldChart:'CT_AnimationChartBuildProperties',bldDgm:'CT_AnimationDgmBuildProperties'}],
  ['CT_ColorMappingOverride',{masterClrMapping:'CT_EmptyElement',overrideClrMapping:'CT_ColorMapping'}],
]);
const color=oneOf('scrgbClr srgbClr hslClr sysClr schemeClr prstClr');
const palette=oneOf('dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink');

// These declarations also occur in non-wordprocessing parts. In DOCX only
// expose global elements and explicitly typed data, never a local-name guess
// from a foreign extension. Defaults remain a read-only projection.
function collect(part:DocxXmlPart,family:Family){
  const strict=family==='strict',a=strict?ns.strictDrawingml:ns.drawingml;
  const r=strict?ns.strictRelationshipAttributes:ns.relationshipAttributes;
  const values:Constraint[]=[];
  const guid=(value:string)=>docxSharedValue('Guid',value,strict);
  function inspect(node:Node,type:string,path:string,host?:Name){
    const children=node.children?.filter(n=>n.name)??[];
    const names=children.map(n=>n.name?.namespaceUri===a?n.name.localName:'?');
    const fail=(field:string,raw?:string)=>values.push({path,type,field,...optionalField('raw', raw),state:'invalid'});
    const content=(ok:boolean)=>{
      if(!ok)fail('children',names.slice(0,32).join(' '));
      else values.push({path,type,field:'children',raw:names.slice(0,32).join(' '),state:'authored'});
    };
    const field=(name:string,check:Check,fallback?:string,uri='',optional=false)=>{
      const raw=node.attributes?.find(x=>x.name.localName===name&&x.name.namespaceUri===uri)?.value;
      if(optional&&raw===undefined)return;
      const state=raw===undefined?(fallback===undefined?'missing':'default'):check(raw)?'authored':'invalid';
      values.push({path,type,field:name,...optionalField('raw', raw),...optionalField('effective', state==='invalid'?undefined:raw??fallback),state});
    };
    const child=(i:number,subtype:string)=>{
      if(children[i])if (children[i]?.name) inspect(children[i],subtype,path+'/'+children[i].name.qualifiedName+'['+(i+1)+']');
    };
    if(node.name?.namespaceUri===a&&globals.has(node.name.localName)&&host&&
      [a,ns.wordprocessingml,ns.strictWordprocessingml,ns.wordprocessingDrawing,ns.strictWordprocessingDrawing].some(uri=>host.namespaceUri===uri) &&
      !(host.namespaceUri===a&&['ext','graphicData'].includes(host.localName)))fail('host',host.qualifiedName);
    const choice=branches.get(type);
    if(choice){
      const label=names[0]??'';
      const valid=names.length===1&&Object.hasOwn(choice,label);
      content(valid);
      if (valid && choice[label] !== undefined) child(0,choice[label]);
      return;
    }
    switch(type){
      case 'CT_AudioFile':case 'CT_VideoFile':case 'CT_QuickTimeFile':
        field('link',text,undefined,r);
        if(type!=='CT_QuickTimeFile')field('contentType',text,undefined,'',true);
        content(!names.length||names.length===1&&names[0]==='extLst');break;
      case 'CT_EmbeddedWAVAudioFile':field('embed',text,undefined,r);field('name',text,'');content(!names.length);break;
      case 'CT_AudioCD':
        content(names.join(' ')==='st end'||names.join(' ')==='st end extLst');
        for(const i of [0,1])if(names[i]===(i?'end':'st'))child(i,'CT_AudioCDTime');
        break;
      case 'CT_AudioCDTime':
        field('track',integer(0n,255n));field('time',integer(0n,4294967295n),'0');content(!names.length);break;
      case 'CT_Ratio':field('n',long);field('d',long);content(!names.length);break;
      case 'CT_Scale2D':
        content(names.join(' ')==='sx sy');
        if(names[0]==='sx')child(0,'CT_Ratio');
        if(names[1]==='sy')child(1,'CT_Ratio');break;
      case 'CT_ColorMRU':content(names.every(color));break;
      case 'CT_AnimationDgmElement':
        field('id',guid,'{00000000-0000-0000-0000-000000000000}');field('bldStep',diagramSteps,'sp');content(!names.length);break;
      case 'CT_AnimationChartElement':
        field('bldStep',chartSteps);field('seriesIdx',int,'-1');field('categoryIdx',int,'-1');content(!names.length);break;
      case 'CT_AnimationDgmBuildProperties':
        field('bld',oneOf('allAtOnce one lvlOne lvlAtOnce'),'allAtOnce');field('rev',bool,'false');content(!names.length);break;
      case 'CT_AnimationChartBuildProperties':
        field('bld',oneOf('allAtOnce series category seriesEl categoryEl'),'allAtOnce');field('animBg',bool,'true');content(!names.length);break;
      case 'CT_EmptyElement':
        for(const attr of node.attributes??[])if(attr.name.namespaceUri!==ns.xmlns&&attr.name.namespaceUri!==xsi)
          fail(attr.name.qualifiedName,attr.value);
        content(!names.length&&!node.children?.some(c=>c.value?.trim()));break;
      case 'CT_ColorMapping':
        for(const key of 'bg1 tx1 bg2 tx2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split(' '))field(key,palette);
        break;
      case 'CT_ClipboardStyleSheet':
        content(names.join(' ')==='themeElements clrMap');
        if(names[1]==='clrMap')child(1,'CT_ColorMapping');break;
      case 'CT_TableStyleList':field('def',guid);content(names.every(n=>n==='tblStyle'));break;
      case 'ST_ShapeID':{
        const raw=node.children?.map(c=>c.value??'').join('')??'';
        values.push({path,type,field:'value',raw,effective:raw.replace(/[ \t\r\n]+/gu,' ').trim(),state:names.length?'invalid':'authored'});
      }
    }
  }
  const bindings=new Map<string,string>();
  function visit(node:Node,path:string){
    let i=0;
    for(const item of node.children??[]){
      if(!item.name)continue;
      const current=path+'/'+item.name.qualifiedName+'['+(++i)+']';
      const restore:[string,string|undefined][]=[];
      let explicit:string|undefined;
      for(const {name,value} of item.attributes??[]){
        if(name.namespaceUri===ns.xmlns){
          const prefix=name.qualifiedName==='xmlns'?'':name.localName;
          restore.push([prefix,bindings.get(prefix)]);
          bindings.set(prefix,value);
        }
        if(name.namespaceUri===xsi&&name.localName==='type')explicit=value.trim();
      }
      const type=item.name.namespaceUri===a?globals.get(item.name.localName):undefined;
      if(type)inspect(item,type,current,node.name);
      else if(explicit){
        const pos=explicit.indexOf(':');
        if(bindings.get(pos===-1?'':explicit.slice(0,pos))===a)inspect(item,explicit.slice(pos+1),current,node.name);
      }
      visit(item,current);
      for(const [prefix,value] of restore)if(value===undefined)bindings.delete(prefix);else bindings.set(prefix,value);
    }
  }
  visit(part.tree,'');
  return values;
}

const cache=new WeakMap<DocxXmlPart,{family:Family;values:Constraint[]}>();
export function docxDrawingDeclarations(part:DocxXmlPart,family:Family,offset:number,limit:number){
  let saved=cache.get(part);
  if(!saved||saved.family!==family){
    saved={family,values:collect(part,family)};
    if(Object.isFrozen(part))cache.set(part,saved);
  }
  const {values}=saved;
  if(!values.length)return;
  const end=Math.min(offset+limit,values.length);
  return {offset,total:values.length,nextOffset:end<values.length?end:undefined,items:values.slice(offset,end).map(v=>({...v}))};
}
