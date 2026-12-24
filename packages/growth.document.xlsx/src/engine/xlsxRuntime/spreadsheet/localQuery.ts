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
import { itemAt } from '@mokrew/contracts/field-values';
import {isList} from './array.js';
import type { OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import {isDeepStrictEqual} from 'node:util';
import {childOoxmlElements,firstOoxmlElement,getOoxmlAttribute,ooxmlElement,ooxmlName} from '@mokrew/document/opc/ooxml/xmlAst';

export const localQueryNamespace='urn:mokrew:xlsx:local-query:1';
export type LocalSourceKind='workbook'|'range'|'folder'|'text';
const sourceKind=(value:unknown):value is LocalSourceKind =>
  value==='workbook'||value==='range'||value==='folder'||value==='text';
const record=(value:unknown):value is Record<string,unknown> =>
  !!value && typeof value==='object' && !isList(value);

function safeName(value:unknown):value is string {
  return typeof value==='string' && !!value.trim() && value.length<=255
    && !/[/\\\u0000-\u001f\ufffe\uffff]/u.test(value);
}

// Store only a local selection recipe. Resolving a source and acquiring access
// to its data are separate, explicit operations performed by the caller.
function safeOptions(value:unknown,depth=0):boolean {
  if(depth>12)return false;
  if(isList(value))return value.every(v=>safeOptions(v,depth+1));
  if(record(value))return Object.entries(value).every(([k,v])=>
    !/^(?:__proto__|prototype|constructor|path|sourcePath|sourceFile|url|token|credentials|password|connectionString)$/iu.test(k)
    && safeOptions(v,depth+1));
  if(typeof value==='string')return !/[\u0000\ufffe\uffff]|(?:^|\s)(?:file:|[a-z]+:\/\/|[a-z]:[\\/]|[/\\]{2}|\.\.[/\\]|\/[^/])/iu.test(value);
  return typeof value!=='number'||Number.isFinite(value);
}

function parseLocalSource(spec:unknown) {
  if(typeof spec!=='string'||spec.length>65536||new TextEncoder().encode(spec).length>65536)return;
  try{
    const source:unknown=JSON.parse(spec);
    if(record(source) && source.version===1 && sourceKind(source.kind) && safeName(source.name) && safeOptions(source))
      return {kind:source.kind,name:source.name,sheet:source.sheet,range:source.range};
  }catch{
    // Unknown extension contents remain in the package, never as a runnable source.
  }
  return undefined;
}

export function localSourceKind(spec:unknown):LocalSourceKind|undefined {
  return parseLocalSource(spec)?.kind;
}

export function localRangeSource(spec:string|undefined) {
  const source=parseLocalSource(spec);
  if(source?.kind!=='range') return;
  const {name,sheet,range}=source;
  if(sheet!=null&&typeof sheet!=='string'||range!=null&&typeof range!=='string')
    throw new TypeError('本地查询引用的工作表或区域无效。');
  return {name,sheet:sheet??undefined,range:range??undefined};
}

export function validateLocalQuery(input:{name:string;spec:string;onlyConnection?:boolean}) {
  if(!input||!safeName(input.name)||!localSourceKind(input.spec)||
      input.onlyConnection!==undefined&&typeof input.onlyConnection!=='boolean')
    throw new TypeError('本地查询名称或来源参数无效，不能保存文件路径或连接凭据。');
}

export function validateLocalConnectionDescription(value:unknown) {
  if(typeof value!=='string'||value.length>1024||!safeOptions(value)
    ||/[/\\\u0000-\u0008\u000b\u000c\u000e-\u001f]|\b(?:password|passwd|token|credentials)\s*[:=]/iu.test(value))
    throw new TypeError('本地连接描述无效，不能包含文件路径或连接凭据。');
}

const textFieldTypes = new Map([
  ['auto','general'],['text','text'],['skip','skip'],['year-month-day','YMD'],
  ['day-month-year','DMY'],['month-day-year','MDY'],
]);
type TextSettings = {
  quote:string; collapse:boolean; delimiters:string[]; breaks:number[];
  fixed:boolean; trailingMinus:boolean; types:string[];
};

function isTextSettings(v:unknown):v is TextSettings {
  return record(v)&&typeof v.quote==='string'&&['','"',"'"].includes(v.quote)
    &&typeof v.fixed==='boolean'&&typeof v.collapse==='boolean'&&typeof v.trailingMinus==='boolean'
    &&isList(v.delimiters)&&v.delimiters.every(ch=>typeof ch==='string')
    &&isList(v.breaks)&&v.breaks.every(pos=>typeof pos==='number')
    &&isList(v.types)&&v.types.every(t=>typeof t==='string');
}

// Keep textPr usable as metadata without resolving a path or delegating
// to a provider. The full wizard recipe is retained in the owned extension.
export function localTextProperties(prefix:string,ns:string,spec:string) {
  const source:unknown=JSON.parse(spec);
  if(!record(source)||source.kind!=='text'||typeof source.name!=='string'||!/\.(?:csv|txt|tsv)$/iu.test(source.name))
    throw new TypeError('本地文本连接只支持 CSV、TSV 和 TXT 文件。');
  const delimiter=typeof source.delimiter==='string' && source.delimiter && source.delimiter!=='auto'?source.delimiter:
    /\.tsv$/iu.test(source.name)?'\t':',';
  const options:unknown=source.textOptions===undefined?
    {fixed:false,delimiters:[delimiter],collapse:false,quote:'"',trailingMinus:true,breaks:[],types:[]}:source.textOptions;
  if(!isTextSettings(options))throw new TypeError('本地文本连接的分隔符或列格式无效。');
  const o=options;
  if(!o.fixed&&!o.delimiters.length||o.delimiters.length>5||o.breaks.length>=16384||o.types.length>16384
    ||o.delimiters.some(v=>typeof v!=='string'||v.length!==1||/[\r\n\u0000]/u.test(v)||v===o.quote)
    ||o.breaks.some((v,i)=>!Number.isSafeInteger(v)||v<1||v>32767||i>0&&v<=itemAt(o.breaks, i-1))
    ||o.types.some(v=>!textFieldTypes.has(v)))
    throw new TypeError('本地文本连接的分隔符或列格式无效。');
  const settings:Record<string,string|number>={sourceFile:'',prompt:0,tab:0};
  const delimiters=new Map([['\t','tab'],[',','comma'],[';','semicolon'],[' ','space']]);
  if(o.fixed)settings.delimited=0;
  else for(const ch of o.delimiters){
    const key=delimiters.get(ch);
    if(key)settings[key]=1;
    else if(settings.delimiter===undefined)settings.delimiter=ch;
    else throw new TypeError('本地文本连接只能指定一个自定义分隔符。');
  }
  if(o.collapse)settings.consecutive=1;
  if(o.quote!=='"')settings.qualifier=o.quote?"singleQuote":"none";
  if(source.header!==undefined&&(typeof source.header!=='number'||!Number.isSafeInteger(source.header)||source.header<0||source.header>50000))
    throw new TypeError('本地文本连接的起始行无效。');
  if(source.header!==undefined&&source.header>1)settings.firstRow=source.header;
  const element=(key:string,attributes:Record<string,string|number>={},children:OoxmlXmlNode[]=[])=>({
    ...ooxmlElement(ooxmlName(prefix,key,ns)),
    attributes:Object.entries(attributes).map(([k,v])=>({name:ooxmlName('',k,''),value:String(v)})),children,
  });
  // A delimited source defaults to general columns. Retain the leading
  // placeholders of each explicitly typed field and every fixed-width break.
  let count=Math.max(o.types.length,o.fixed?o.breaks.length+1:1);
  if(!o.fixed)while(count>1&&o.types[count-1]==='auto')count--;
  const fields=Array.from({length:count},(_,i)=>{
    const type=textFieldTypes.get(o.types[i]??'auto');
    if(!type)throw new Error('Unknown XLSX text field type');
    return element('textField',{...(type!=='general'?{type}:{}),...(o.fixed?{position:o.breaks[i-1]??0}:{})});
  });
  return element('textPr',settings,[element('textFields',{},fields)]);
}

export function localQueryNode(node:{name:{namespaceUri:string}}) {
  const ns=node.name.namespaceUri;
  const list=firstOoxmlElement(node,ns,'extLst');
  if(!list)return;
  const owned=childOoxmlElements(list,ns,'ext').filter(e=>getOoxmlAttribute(e,'','uri')===localQueryNamespace);
  if(owned.length!==1)return;
  const recipes=childOoxmlElements(itemAt(owned, 0),localQueryNamespace,'source');
  return recipes.length===1 ? recipes[0] : undefined;
}

export function readLocalQuery(node:{name:{namespaceUri:string}}) {
  const recipe=localQueryNode(node);
  const spec=getOoxmlAttribute(recipe,'','spec');
  return spec!==undefined&&localSourceKind(spec)?{localSpec:spec}:{};
}

export function localQueryTitle(node:{name:{namespaceUri:string}}) {
  const title=getOoxmlAttribute(localQueryNode(node),'','title');
  return safeName(title)?title:undefined;
}

const recipes:Record<string,string>={
  type:'column type',rename:'column name',move:'column to',remove:'columns',keep:'columns',
  sort:'column descending',filter:'column test value',replace:'column find replacement',rows:'action count',
  nonempty:'',promote:'',demote:'',transpose:'',unique:'columns',fill:'column direction',format:'column style',
  copy:'column name',split:'column delimiter',merge:'columns delimiter name',calculate:'column other op name',
  condition:'column equals yes no name',group:'column by op name',unpivot:'columns attribute value',pivot:'column value',
};
const choices:Record<string,string[]>={
  type:['text','number','integer','boolean','date'],to:['first','left','right','last'],
  test:['contains','equals','different','empty','nonempty','above','below'],
  action:['keepTop','keepBottom','removeTop','removeBottom'],style:['trim','lower','upper'],direction:['up','down'],
};
function validStep(step:unknown) {
  if (!record(step)||typeof step.kind!=='string'||!Object.hasOwn(recipes,step.kind))return false;
  const keys=(recipes[step.kind]??'').split(' ').filter(Boolean);
  return Object.keys(step).length===keys.length+1 && keys.every(key=>{
    const value=step[key];
    if(key==='descending')return typeof value==='boolean';
    if(key==='count')return Number.isSafeInteger(value)&&Number(value)>=0;
    if(key==='columns')return isList(value)&&value.length>0&&value.every(s=>typeof s==='string'&&s.trim());
    if(typeof value!=='string')return false;
    if(key==='op')return (step.kind==='group'?['count','sum','average','max','min']:['+','-','*','/']).includes(value);
    if(choices[key])return choices[key].includes(value);
    return !['column','name','by','other'].includes(key)||!!value.trim();
  });
}

export function validateLocalQueryUpdate(previous:string|undefined,next:string) {
  if(!previous||!localSourceKind(previous)||!localSourceKind(next))
    throw new TypeError('只能修改已保存的本地查询步骤。');
  const original:unknown=JSON.parse(previous),updated:unknown=JSON.parse(next);
  if(!record(original)||!record(updated))throw new TypeError('只能修改已保存的本地查询步骤。');
  const steps=updated.steps;
  if(!isList(steps)||steps.length>256||!steps.every(validStep))
    throw new TypeError('本地查询步骤无效。');
  delete original.steps;
  delete updated.steps;
  if(!isDeepStrictEqual(original,updated))throw new Error('修改查询步骤时不能更换来源。');
  return steps.some(step=>record(step) && step.kind==='sort');
}

// Estimate widths for a detached import before a window or a font provider
// exists. External stores these columns in thirteenths of a digit for the default
// 11 pt font. Retain the longest line and allow space for the filter control.
function characterUnits(ch:string) {
  if (/\p{Mark}/u.test(ch))return 0;
  if (/[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Extended_Pictographic}\uff01-\uff60]/u.test(ch))return 29;
  if ('MWm@%'.includes(ch))return 22;
  if ('CDGHNOQUw'.includes(ch))return 18;
  if ('AVXY'.includes(ch))return 17;
  if ('EF'.includes(ch))return 15;
  if ('IJil!| ,'.includes(ch))return 6;
  if (/[A-Z]/u.test(ch))return 16;
  if ('ftr()'.includes(ch))return 9;
  if ('sc'.includes(ch))return 10;
  if ('vz'.includes(ch))return 11;
  if ('xy'.includes(ch))return 12;
  if ('bdghnopq'.includes(ch))return 14;
  if ('.:;'.includes(ch))return 5;
  return ch==='\t'?52:13;
}
export function queryColumnWidths(values:readonly (readonly unknown[])[],headerPadding=26) {
  const widths=Array<number>(itemAt(values, 0).length).fill(0);
  for (const [row,cells] of values.entries()) {
    for (const [index,value] of cells.entries()) {
      if(value==null||widths[index]===255)continue;
      const pad=row===0?headerPadding:27;
      let width=0,max=0;
      for(const ch of String(value)) {
        width=ch==='\n'||ch==='\r'?0:width+characterUnits(ch);
        max=Math.max(max,width);
        if(max+pad>=255*13)break;
      }
      widths[index]=Math.max(itemAt(widths, index),Math.min(255,Number(((max+pad)/13).toPrecision(15))));
    }
  }
  return widths;
}
