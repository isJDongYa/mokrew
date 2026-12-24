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

type Family='strict'|'transitional';
type Name={localName:string;namespaceUri:string;qualifiedName:string};
type Node={kind:string;name?:Name;attributes?:readonly {name:Name;value:string}[];children?:readonly Node[];value?:string};
const words=(value:string)=>new Set(value.split(' '));
const tokens:Record<string,Set<string>>={
  CalendarType:words('gregorian gregorianUs gregorianMeFrench gregorianArabic hijri hebrew taiwan japan thai korea saka gregorianXlitEnglish gregorianXlitFrench none'),
  VerticalAlignRun:words('baseline superscript subscript'),XAlign:words('left center right inside outside'),
  YAlign:words('inline top center bottom inside outside'),ConformanceClass:words('strict transitional'),
  AlgClass:words('hash custom'),CryptProv:words('rsaAES rsaFull custom'),AlgType:words('typeAny custom'),
  OnOff1:words('on off'),TrueFalse:words('t f true false'),TrueFalseBlank:words('t f true false  True False'),
};
const legacy=words('AlgClass CryptProv AlgType ColorType OnOff1 TrueFalse TrueFalseBlank');
const noControl=/^[\u0009\u000a\u000d\u0020-\ud7ff\ue000-\ufffd\u{10000}-\u{10ffff}]*$/u;
const nameStart='A-Z_a-z\\u00c0-\\u00d6\\u00d8-\\u00f6\\u00f8-\\u02ff\\u0370-\\u037d\\u037f-\\u1fff\\u200c-\\u200d\\u2070-\\u218f\\u2c00-\\u2fef\\u3001-\\ud7ff\\uf900-\\ufdcf\\ufdf0-\\ufffd\\u{10000}-\\u{effff}';
const xmlName=new RegExp('^['+nameStart+']['+nameStart+'.0-9\\u00b7\\u0300-\\u036f\\u203f-\\u2040-]{0,254}$','u');
const trim=(s:string)=>s.replace(/^[ \t\n\r]+|[ \t\n\r]+$/gu,'');
const length=/^-?[0-9]+(?:\.[0-9]+)?(?:mm|cm|in|pt|pc|pi)$/u;
const unsigned=(s:string)=>{
  const t=trim(s);
  if(!/^(?:\+?[0-9]+|-0+)$/u.test(t))return false;
  // This type is an unsignedLong. Avoid rounding through a JS number.
  const digits=t.replace(/^[+-]?0*/u,'')||'0';
  return digits.length<20||digits.length===20&&digits<='18446744073709551615';
};
export function docxSharedValue(type:string,raw:string,strict:boolean):boolean {
  if(strict&&legacy.has(type)||!noControl.test(raw))return false;
  if(Object.hasOwn(tokens,type))return tokens[type]?.has(raw) ?? false;
  switch(type){
    case 'Lang':case 'String':case 'Xstring':case 'ColorType':return true;
    case 'HexColorRGB':return /^[A-Fa-f0-9]{6}$/u.test(trim(raw));
    case 'Panose':return /^[A-Fa-f0-9]{20}$/u.test(trim(raw));
    case 'Guid':return /^\{[0-9A-F]{8}-(?:[0-9A-F]{4}-){3}[0-9A-F]{12}\}$/u.test(trim(raw));
    case 'OnOff':return !strict&&tokens.OnOff1?.has(raw)||['1','0','true','false'].includes(trim(raw));
    case 'XmlName':return xmlName.test(trim(raw));
    case 'UnsignedDecimalNumber':return unsigned(raw);
    case 'TwipsMeasure':return unsigned(raw)||!raw.startsWith('-')&&length.test(raw);
    case 'UniversalMeasure':return length.test(raw);
    case 'PositiveUniversalMeasure':return !raw.startsWith('-')&&length.test(raw);
    case 'Percentage':return /^-?\d+(?:\.\d+)?%$/u.test(raw);
    case 'PositivePercentage':return /^\d+(?:\.\d+)?%$/u.test(raw);
    case 'FixedPercentage':return /^-?(?:100|\d\d?)(?:\.\d\d?)?%$/u.test(raw);
    case 'PositiveFixedPercentage':return /^(?:100|\d\d?)(?:\.\d\d?)?%$/u.test(raw);
    default:return false;
  }
}
const flags=words('b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden rtl cs specVanish oMath keepNext keepLines pageBreakBefore widowControl suppressLineNumbers');
const controls:Record<string,string>={guid:'Guid',tabIndex:'UnsignedDecimalNumber',calendar:'CalendarType',vertAlign:'VerticalAlignRun',panose1:'Panose',alias:'String',tag:'String'};
const percents:Record<string,string>={
  red:'Percentage',green:'Percentage',blue:'Percentage',lum:'Percentage',sat:'Percentage',lumOff:'Percentage',lumMod:'Percentage',
  tint:'PositiveFixedPercentage',shade:'PositiveFixedPercentage',alpha:'PositiveFixedPercentage',alphaOff:'FixedPercentage',
  alphaMod:'PositivePercentage',hueMod:'PositivePercentage',
};
const colorNodes=words('scrgbClr srgbClr hslClr sysClr schemeClr prstClr');
const colorKeys=words('fillcolor strokecolor color chromakey');
const toggles=words('print filled stroked insetpen');
type Field={path:string;type:string;raw?:string;status:'missing'|'default'|'valid'|'invalid';unit?:string;member?:string;effective?:string};
function collect(part:DocxXmlPart,family:Family):Field[]{
 const strict=family==='strict',word=strict?ns.strictWordprocessingml:ns.wordprocessingml;
 const drawing=strict?ns.strictDrawingml:ns.drawingml,chart=strict?ns.strictChart:ns.chart;
 const fields:Field[]=[];
 function walk(node:Node,key:string,parent?:Name){
  if(node.name){
   const {namespaceUri:uri,localName:name}=node.name;
   const value=(type:string,attribute:string,raw:string|undefined,fallback?:string)=>{
    const valid=raw!==undefined&&docxSharedValue(type,raw,strict);
    let unit:string|undefined,member:string|undefined,effective:string|undefined;
    if(raw!==undefined&&valid){
      if(type==='TwipsMeasure'){
        member=unsigned(raw)?'ST_UnsignedDecimalNumber':'ST_PositiveUniversalMeasure';
        unit=unsigned(raw)?'twip':raw.slice(-2);
      }else if(type.endsWith('UniversalMeasure'))unit=raw.slice(-2);
      else if(type.endsWith('Percentage'))unit='%';
      else if(type==='OnOff')member=tokens.OnOff1?.has(raw)?'ST_OnOff1':'boolean';
      if(type==='Guid'||type==='XmlName')effective=trim(raw);
    }
    if(raw===undefined)effective=fallback;
    fields.push({type:'ST_'+type,path:key+attribute,...optionalField('raw', raw),...optionalField('member', member),...optionalField('unit', unit),...optionalField('effective', effective),
      status:raw===undefined?fallback===undefined?'missing':'default':valid?'valid':'invalid'});
   };
   function field(attr:string,type:string,required=false,fallback?:string){
    const nsName=uri===word?word:'';
    const a=node.attributes?.find(a=>a.name.namespaceUri===nsName&&a.name.localName===attr);
    if(a||required||fallback!==undefined)value(type,'/@'+(a?.name.qualifiedName??attr),a?.value,fallback);
   }
   if(uri===word){
    if(Object.hasOwn(controls,name) && controls[name] !== undefined)field('val',controls[name],true);
    else if(flags.has(name))field('val','OnOff',false,'true');
    else if(name==='lang'||name==='themeFontLang')for(const k of ['val','eastAsia','bidi'])field(k,'Lang');
    else if(name==='document')field('conformance','ConformanceClass');
    else if(name==='smartTag'||name==='customXml')field('element','XmlName',true);
    else if(name==='framePr'){
      field('xAlign','XAlign');field('yAlign','YAlign');
      for(const k of ['w','h','hSpace','vSpace'])field(k,'TwipsMeasure');
      for(const k of ['x','y']){
        const a=node.attributes?.find(a=>a.name.namespaceUri===word&&a.name.localName===k);
        if(a&&!/^[+-]?\d+$/u.test(trim(a.value)))value('UniversalMeasure','/@'+a.name.qualifiedName,a.value);
      }
    }else if(name==='tblpPr'){
      field('tblpXSpec','XAlign');field('tblpYSpec','YAlign');
    }else if(name==='writeProtection'||name==='documentProtection'){
      field('cryptProviderType','CryptProv');field('cryptAlgorithmClass','AlgClass');field('cryptAlgorithmType','AlgType');
    }else if(name==='bookmarkStart')field('name','String',true);
    else if(name==='color'){
      const a=node.attributes?.find(a=>a.name.namespaceUri===word&&a.name.localName==='val');
      if(a?.value!=='auto')field('val','HexColorRGB',true);
    }
   }else if(uri===drawing){
    if(name==='srgbClr')field('val','HexColorRGB',true);
    if(name==='sysClr')field('lastClr','HexColorRGB');
    if(['latin','ea','cs','sym'].includes(name))field('panose','Panose');
    if(parent?.namespaceUri===drawing&&colorNodes.has(parent.localName)&&Object.hasOwn(percents,name)&&percents[name]!==undefined){
      const a=node.attributes?.find(a=>!a.name.namespaceUri&&a.name.localName==='val');
      // An integer in a Transitional transform belongs to its DrawingML
      // branch. Shared percentages are the explicit percent strings.
      if(strict||!a||!/^\s*[+-]?\d+\s*$/u.test(a.value))field('val',percents[name],true);
    }
   }else if(uri===chart){
    if(name==='pageSetup'){
      field('paperWidth','PositiveUniversalMeasure');field('paperHeight','PositiveUniversalMeasure');
    }else if(name==='numFmt'||name==='pt')field('formatCode','Xstring');
    else if(name==='v'||name==='formatCode')value('Xstring','',node.children?.filter(c=>c.kind==='text').map(n=>n.value).join('')??'');
   }else if(!strict&&uri===ns.vml){
    if(name==='h')field('switch','TrueFalseBlank');
    for(const a of node.attributes??[])if(!a.name.namespaceUri){
      const k=a.name.localName;
      if(colorKeys.has(k))value('ColorType','/@'+k,a.value);
      if(toggles.has(k))value('TrueFalse','/@'+k,a.value);
    }
   }
  }
  for(const [i,child] of (node.children??[]).entries()){
    if(child.kind==='element' && child.name)walk(child,key+'/'+child.name.qualifiedName+'['+i+']',node.name);
  }
 }
 walk(part.tree,part.path);
 return fields;
}
const indices=new WeakMap<DocxXmlPart,{family:Family;fields:Field[]}>();
export function docxSharedValues(part:DocxXmlPart,family:Family,offset:number,limit:number){
 let index=indices.get(part);
 if(!index||index.family!==family){
   index={family,fields:collect(part,family)};
   if(Object.isFrozen(part))indices.set(part,index);
 }
 const {fields}=index;
 if(!fields.length)return;
 const end=Math.min(offset+limit,fields.length);
 return {offset,total:fields.length,nextOffset:end<fields.length?end:undefined,items:fields.slice(offset,end).map(item=>({...item}))};
}
