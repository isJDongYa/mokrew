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
import { tableKeys, optionalField, itemAt } from '@mokrew/contracts/field-values';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {childOoxmlElements, getOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {docxXmlPartLocations, type DocxXmlPart} from './xmlPart.js';

type Name = {namespaceUri:string; localName:string; qualifiedName:string};
type Element = {name:Name; attributes:{name:Name; value:string}[]; children:{kind:string; value?:string}[]};
type Family = 'strict'|'transitional';
type Property = {path:string; name:string; namespace:string; sourceSpan?:{start:number;end:number};
  attributes:Record<string,string>; text?:string; length?:number; defaulted?:string[]};
type Problem = {path:string; code:string; value?:string};
const children=(node:Element | DocxXmlPart['tree']):Element[]=>childOoxmlElements(node,undefined,undefined);
const attr=(node:Element,name:string,uri=''):string|undefined=>getOoxmlAttribute(node,uri,name);
const names=(value:string)=>new Set(value.split(' '));
const vector=names('variant i1 i2 i4 i8 ui1 ui2 ui4 ui8 r4 r8 lpstr lpwstr bstr date filetime bool cy error clsid');
const array=names('variant i1 i2 i4 int ui1 ui2 ui4 uint r4 r8 decimal bstr date bool cy error');
const binary=names('blob oblob stream ostream storage ostorage vstream');
const variants=new Set([...vector,...array,...binary,'empty','null','array','vector']);
const extendedInt=names('Pages Words Characters Lines Paragraphs Slides Notes TotalTime HiddenSlides MMClips CharactersWithSpaces DocSecurity');
const extendedBool=names('ScaleCrop LinksUpToDate SharedDoc HyperlinksChanged');
const extendedVector=names('HeadingPairs TitlesOfParts HLinks');
const extendedNames=new Set([...extendedInt,...extendedBool,...extendedVector,...names('Template Manager Company PresentationFormat HyperlinkBase DigSig Application AppVersion')]);
const sources=names('ArticleInAPeriodical Book BookSection JournalArticle ConferenceProceedings Report SoundRecording Performance Art DocumentFromInternetSite InternetSite Film Interview Patent ElectronicSource Case Misc');
const roles=names('Artist Author BookAuthor Compiler Composer Conductor Counsel Director Editor Interviewee Interviewer Inventor Performer ProducerName Translator Writer');
const sourceFields=names('AbbreviatedCaseNumber AlbumTitle Author BookTitle Broadcaster BroadcastTitle CaseNumber ChapterNumber City Comments ConferenceName CountryRegion Court Day DayAccessed Department Distributor Edition Guid Institution InternetSiteTitle Issue JournalName LCID Medium Month MonthAccessed NumberVolumes Pages PatentNumber PeriodicalTitle ProductionCompany PublicationTitle Publisher RecordingNumber RefOrder Reporter SourceType ShortTitle StandardNumber StateProvince Station Tag Theater ThesisType Title Type URL Version Volume Year YearAccessed');
const guid=/^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/u;
const supportedEdit=names('lpwstr lpstr bstr bool i4 r8 filetime');
const sizes:Record<string,number>={i1:8,i2:16,i4:32,int:32,i8:64,ui1:8,ui2:16,ui4:32,uint:32,ui8:64};
function inRange(type:string,text:string) {
  if (!/^[+-]?\d+$/u.test(text)) return false;
  const digits=text.replace(/^[+-]?0*/u,'');
  if(digits.length>20)return false;
  const value=(text.startsWith('-')?-1n:1n)*BigInt(digits||'0');
  const bits=sizes[type];
  if (bits === undefined) return false;
  return (type.startsWith('u')?BigInt.asUintN(bits,value):BigInt.asIntN(bits,value))===value;
}
function matches(type:string,raw:string) {
  const text=raw.trim();
  if(Object.hasOwn(sizes,type))return inRange(type,text);
  if(binary.has(type)) {
    const b=raw.replace(/[\t\r\n ]+/gu,'');
    return b.length%4===0 && /^[a-zA-Z0-9+/]*={0,2}$/u.test(b) && Buffer.from(b,'base64').toString('base64')===b;
  }
  switch(type) {
    case 'empty':case 'null':return raw==='';
    case 'cy':return /^[0-9]*\.[0-9]{4}$/u.test(text);
    case 'error':return /^0x[0-9A-Za-z]{8}$/u.test(text);
    case 'clsid':return guid.test(raw);
    case 'bool':return /^(?:0|1|true|false)$/u.test(text);
    case 'decimal':return /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/u.test(text);
    case 'r4':case 'r8':return /^(?:-?INF|NaN|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)$/u.test(text);
    case 'date':case 'filetime':{
      const m=/^(-?)(\d{4,})-(\d\d)-(\d\d)T(\d\d):([0-5]\d):([0-5]\d)(?:\.(\d+))?(?:Z|[+-](?:0\d|1[0-3]):[0-5]\d|[+-]14:00)?$/u.exec(text);
      if(!m?.[2]||/^0+$/u.test(m[2])||m[2].length>4 && m[2].startsWith('0'))return false;
      const year=Number(m[2].slice(-4)),month=Number(m[3]),day=Number(m[4]),hour=Number(m[5]);
      const leap=year%4===0&&(year%100!==0||year%400===0);
      const last=[0,31,leap?29:28,31,30,31,30,31,31,30,31,30,31][month]??0;
      return day>=1 && day<=last && (hour<24 || hour===24&&m[6]==='00'&&m[7]==='00'&&!/[1-9]/u.test(m[8]??''));
    }
    default:return true;
  }
}
// Part 1 §15.2.1 names a different namespace from the two schemas.
// Accept that root explicitly but never mix the child vocabularies.
export const additionalCharacteristics='http://schemas.openxmlformats.org/officeDocument/2006/additionalCharacteristics';
export function characteristicNamespace(uri:string) {
  return uri===additionalCharacteristics||uri===vocabulary('strict').characteristics||uri===vocabulary('transitional').characteristics;
}
function vocabulary(profile:Family) {
  const strict=profile==='strict';
  const base=strict?'http://purl.oclc.org/ooxml/officeDocument/':'http://schemas.openxmlformats.org/officeDocument/2006/';
  return {custom:strict?base+'customProperties':ns.customProperties,extended:strict?base+'extendedProperties':ns.extendedProperties,
    value:base+'docPropsVTypes', library:strict?'http://purl.oclc.org/ooxml/schemaLibrary/main':'http://schemas.openxmlformats.org/schemaLibrary/2006/main',
    data:base+'customXml',characteristics:base+'characteristics', bibliography:base+'bibliography'};
}

// This is a paged view of the current XML AST. Do not flatten VT arrays into
// JS numbers or strings, and never read an external schema or linkTarget.
export function docxPropertyView(part:DocxXmlPart,family:Family,contentType:string|undefined,offset:number,limit:number) {
  const root=children(part.tree)[0];
  if(!root)return;
  const v=vocabulary(family);
  const other=vocabulary(family==='strict'?'transitional':'strict');
  const roots={custom:'Properties',extended:'Properties',data:'datastoreItem',characteristics:'additionalCharacteristics',library:'schemaLibrary',bibliography:'Sources'};
  type Host=keyof typeof roots;
  const fromType:Record<string,Host>={
    'application/vnd.openxmlformats-officedocument.custom-properties+xml':'custom',
    'application/vnd.openxmlformats-officedocument.extended-properties+xml':'extended',
    'application/vnd.openxmlformats-officedocument.customXmlProperties+xml':'data',
  };
  if(root.name.namespaceUri===additionalCharacteristics)v.characteristics=additionalCharacteristics;
  const host=contentType&&Object.hasOwn(fromType,contentType)?fromType[contentType]:
    tableKeys(roots).find(k=>root.name.namespaceUri===v[k]||root.name.namespaceUri===other[k]);
  const embedded=!host&&root.name.localName==='settings'&&children(root).filter(e=>e.name.localName==='schemaLibrary');
  if(!host&&(!embedded||!embedded.length))return;
  const spans=docxXmlPartLocations(part);
  const items:Property[]=[],issues:Problem[]=[];
  const pids=new Set<string>(),labels=new Set<string>();
  let total=0,issueCount=0;
  function walk(n:Element,path:string,context:Host|'value',parent?:Element,ancestors=0) {
    const name=n.name.localName,uri=n.name.namespaceUri,expected=v[context],nodes=children(n);
    const problem=(code:string,value?:string,location=path)=>{
      issueCount++;
      if(issues.length<64)issues.push({path:location,code,...(value!==undefined?{value:value.slice(0,128)}:{})});
    };
    const childPath=(c:Element,i:number)=>path+'/'+c.name.qualifiedName+'['+i+']';
    if(ancestors>128){problem('nested-value-limit');return}
    const text=n.children.filter(c=>c.kind==='text'||c.kind==='cdata').map(c=>c.value).join('');
    const current=total++;
    const item:Property={path,name,namespace:uri,attributes:{},...optionalField('sourceSpan', spans?.get(n))};
    if(current>=offset&&items.length<limit)items.push(item);
    if(uri!==expected || (!parent&&context!=='value'&&name!==roots[context])) {
      problem('unexpected-property-host',uri);return;
    }
    const qualified=context==='data'||context==='library';
    const attribute=(key:string)=>attr(n,key,qualified?expected:'');
    function attributes(required:string[],optional:string[]=[]){
      for(const key of required)if(attribute(key)===undefined)problem('missing-attribute',key,path+'/@'+key);
      for(const a of n.attributes){
        if(a.name.namespaceUri===ns.xmlns)continue;
        const key=a.name.localName;
        if(a.name.namespaceUri!==(qualified?expected:'') || !(required.includes(key)||optional.includes(key))) {
          problem('unexpected-attribute',a.name.qualifiedName,path+'/@'+a.name.qualifiedName);continue;
        }
        item.attributes[key]=a.value.slice(0,4096);
      }
    }
    const lexical=(type:string,key:string)=>{
      const value=attribute(key);
      if(value!==undefined&&!matches(type,value))problem('invalid-'+type,value,path+'/@'+key);
    };
    function branches(allowed:ReadonlySet<string>,next:Host|'value'=context,min=0,max=Infinity){
      if(text.trim())problem('unexpected-text');
      if(nodes.length<min||nodes.length>max)problem('invalid-child-count',String(nodes.length));
      nodes.forEach((c,i)=>{
        const location=childPath(c,i);
        if(!allowed.has(c.name.localName)){problem('unexpected-child',c.name.localName,location);return}
        walk(c,location,next,n,ancestors+1);
      });
    }
    const scalar=(type:string)=>{
      if(nodes.length)problem('unexpected-child',itemAt(nodes, 0).name.localName,childPath(itemAt(nodes, 0),0));
      if(!matches(type,text))problem('invalid-'+type,text);
      item.length=text.length;
      if(!binary.has(type))item.text=text.slice(0,4096);
    };
    switch(context){
      case 'custom':{
        if(!parent){attributes([]);branches(names('property'));return}
        attributes(['fmtid','pid'],['name','linkTarget']);
        lexical('clsid','fmtid');lexical('int','pid');
        const pid=attribute('pid'),label=attribute('name');
        if(pid!==undefined&&inRange('int',pid.trim())){
          const id=String(Number(pid));
          if(pids.has(id))problem('duplicate-pid',id);
          pids.add(id);
        }
        if(label!==undefined){if(labels.has(label))problem('duplicate-name',label);labels.add(label)}
        if(nodes[0]?.name.localName==='variant')problem('variant-needs-container');
        branches(variants,'value',1,1);return;
      }
      case 'extended':{
        attributes([]);
        if(!parent){
          const seen=new Set<string>();
          nodes.forEach((c,i)=>{if(seen.has(c.name.localName))problem('duplicate-property',c.name.localName,childPath(c,i));seen.add(c.name.localName)});
          branches(extendedNames);return;
        }
        if(extendedVector.has(name)){
          branches(names('vector'),'value',1,1);
          if(nodes[0]&&attr(nodes[0],'baseType')!==(name==='TitlesOfParts'?'lpstr':'variant'))problem('invalid-property-vector');
        }else if(name==='DigSig')branches(names('blob'),'value',1,1);
        else scalar(extendedInt.has(name)?'int':extendedBool.has(name)?'bool':'string');
        return;
      }
      case 'value':{
        if(name==='variant'){attributes([]);branches(variants,'value',1,1);return}
        if(name!=='vector'&&name!=='array'){
          attributes([],name==='vstream'?['version']:[]);
          if(name==='vstream')lexical('clsid','version');
          scalar(name);return;
        }
        const isVector=name==='vector', allowed=isVector?vector:array, base=attr(n,'baseType');
        attributes(isVector?['baseType','size']:['baseType','lBounds','uBounds']);
        if(base!==undefined&&!allowed.has(base))problem('invalid-base-type',base);
        let length:number|undefined;
        if(isVector){
          lexical('uint','size');length=Number(attr(n,'size'));
        }else{
          lexical('int','lBounds');lexical('int','uBounds');
          length=Number(attr(n,'uBounds'))-Number(attr(n,'lBounds'))+1;
        }
        if(Number.isFinite(length)&&length!==nodes.length)problem('mismatched-value-count',String(length));
        nodes.forEach((c,i)=>{if(c.name.localName!==base)problem('mismatched-value-type',c.name.localName,childPath(c,i))});
        branches(allowed,'value',1);return;
      }
      case 'data':{
        if(!parent){attributes(['itemID']);lexical('clsid','itemID');branches(names('schemaRefs'),'data',0,1)}
        else if(name==='schemaRefs'){attributes([]);branches(names('schemaRef'))}
        else {attributes(['uri']);branches(new Set<string>())}
        return;
      }
      case 'library':{
        if(!parent){attributes([]);branches(names('schema'));return}
        attributes([],['uri','manifestLocation','schemaLocation','schemaLanguage']);
        if(attribute('uri')===undefined){item.attributes.uri='';item.defaulted=['uri']}
        branches(new Set<string>());return;
      }
      case 'characteristics':{
        if(!parent){attributes([]);branches(names('characteristic'));return}
        attributes(['name','relation','val'],['vocabulary']);
        const relation=attribute('relation');
        if(relation!==undefined&&!names('ge le gt lt eq').has(relation))problem('invalid-relation',relation);
        branches(new Set<string>());return;
      }
      case 'bibliography':{
        attributes([],parent?[]:['SelectedStyle','StyleName','URI']);
        if(!parent)branches(names('Source'));
        else if(name==='Source')branches(sourceFields);
        else if(parent.name.localName==='Source'){
          if(name==='Author')branches(roles);
          else {scalar('string');if(name==='SourceType'&&!sources.has(text))problem('invalid-source-type',text)}
        }else if(parent.name.localName==='Author'&&roles.has(name)){
          const corporate=name==='Author'||name==='Performer';
          branches(names(corporate?'NameList Corporate':'NameList'),context,corporate?0:1,1);
        }else if(name==='NameList')branches(names('Person'),context,1);
        else if(name==='Person'){
          const fields=['Last','First','Middle'];let last=-1;
          nodes.forEach((c,i)=>{const index=fields.indexOf(c.name.localName);if(index<last)problem('incorrect-name-order',c.name.localName,childPath(c,i));last=index});
          branches(new Set(fields));
        }else scalar('string');
      }
    }
  }
  if(host)walk(root,'/'+root.name.qualifiedName,host);
  else if(embedded)embedded.forEach((entry,i)=>walk(entry,'/'+root.name.qualifiedName+'/'+entry.name.qualifiedName+'['+i+']','library'));
  const end=offset+items.length;
  return {kind:host??'library',offset,total,items,issueCount,issues,nextOffset:end<total?end:undefined};
}

export function checkDocxPropertyTarget(part:DocxXmlPart|undefined,command:{name?:unknown;remove?:unknown;value?:unknown;valueType?:unknown}) {
  if(command.remove!==true&&command.valueType==='filetime'&&typeof command.value==='string'&&!matches('filetime',command.value))
    throw new TypeError('自定义属性时间超出日历或时区范围');
  if(!part||typeof command.name!=='string')return;
  const root=children(part.tree)[0];
  if(!root)return;
  const name=command.name.trim();
  const target=children(root).filter(c=>c.name.localName==='property'&&attr(c,'name')===name);
  if(!target.length)return;
  const node=itemAt(target, 0),values=children(node),value=values[0];
  const family=root.name.namespaceUri===ns.customProperties?'transitional':'strict';
  const v=vocabulary(family);
  const pid=attr(node,'pid');
  const ambiguous=target.length!==1||node.name.namespaceUri!==v.custom||!pid||!inRange('int',pid.trim())||
    !guid.test(attr(node,'fmtid')??'')||children(root).some(c=>c!==node&&c.name.localName==='property'&&Number(attr(c,'pid'))===Number(pid));
  if(ambiguous||values.length!==1||!value||value.name.namespaceUri!==v.value)
    throw new Error(part.path+' /Properties/property · 无法唯一定位自定义属性 “'+name+'”');
  if(command.remove!==true&&(!supportedEdit.has(value.name.localName)||children(value).length||
      value.attributes.some(a=>a.name.namespaceUri!==ns.xmlns)))
    throw new Error(part.path+' /Properties/property/'+value.name.qualifiedName+' · 此类型保留原值，不支持标量覆盖');
}

// Fields and the scalar inspector share this compact projection. Nameless
// records, containers and malformed inputs remain visible in the package AST.
export function projectDocxCustomProperties(tree:DocxXmlPart['tree']) {
  const root=children(tree)[0];
  if(!root||root.name.localName!=='Properties')return [];
  const v=vocabulary(root.name.namespaceUri===ns.customProperties?'transitional':'strict');
  if(root.name.namespaceUri!==v.custom)return [];
  return children(root).flatMap(node=>{
    if(node.name.namespaceUri!==v.custom||node.name.localName!=='property')return [];
    const name=attr(node,'name'),formatId=attr(node,'fmtid'),pid=attr(node,'pid');
    const values=children(node),first=values[0];
    if(!name||!formatId||!pid||!inRange('int',pid.trim())||values.length!==1||!first||first.name.namespaceUri!==v.value)return [];
    const valueType=first.name.localName;
    if(!variants.has(valueType)||children(first).length)return [];
    const text=first.children.filter(n=>n.kind==='text'||n.kind==='cdata').map(n=>n.value).join('');
    if(!matches(valueType,text))return [];
    let value:string|number|boolean=text;
    if(valueType==='bool')value=['true','1'].includes(text.trim());
    else if(Object.hasOwn(sizes,valueType)&&Number.isSafeInteger(Number(text)))value=Number(text);
    else if((valueType==='r4'||valueType==='r8')&&Number.isFinite(Number(text)))value=Number(text);
    return [Object.freeze({name,propertyId:Number(pid),formatId,valueType,value})];
  });
}
