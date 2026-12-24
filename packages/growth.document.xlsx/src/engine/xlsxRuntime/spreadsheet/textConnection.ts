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
import type { XlsxDateSystem } from '@mokrew/xlsx-shared/date-serial';
import { itemAt, isObject } from '@mokrew/contracts/field-values';
// ECMA-376 P1 §§18.13.10–12 and P4 §15.7.1. The workbook's URI is
// metadata only. Import is possible only from an explicit byte payload.
import {createHash} from 'node:crypto';
import {sheetColumn} from '@mokrew/document/sheet-layout';
import {ooxmlName,setOoxmlAttribute} from '@mokrew/document/opc/ooxml/xmlAst';
import {attr,children,flag,type Element} from './linkedExtension.js';
import {uint} from './sourceExtensionHost.js';
import {xlsxDateTimeToSerial} from './dateSerial.js';

const origins = ['mac','win','dos','lin','other'];
const fieldTypes = ['general','text','MDY','DMY','YMD','MYD','DYM','YDM','skip','EMD'];
const selectorKeys = ['fileType','characterSet','codePage'];
const maxCells = 50_000;
type Scalar = string | number | boolean | null;

export function readTextSettings(node:Element) {
  const ns=node.name.namespaceUri;
  const [list]=children(node,ns,'textFields');
  if (children(node,ns).length!==Number(!!list)) throw new Error('Invalid textPr children');
  const fields=list?children(list,ns,'textField'):[];
  if (list && (fields.length!==children(list,ns).length || fields.length!==uint(list,'count','',fields.length)))
    throw new Error('Invalid textFields count');
  const fileType=attr(node,'fileType')??'win';
  const qualifier=attr(node,'qualifier')??'doubleQuote';
  if (!origins.includes(fileType) || !['doubleQuote','singleQuote','none'].includes(qualifier))
    throw new Error('Invalid textPr fileType or qualifier');
  const bool=(key:string,fallback=false)=>attr(node,key)===undefined?fallback:flag(node,key);
  return Object.freeze({
    sourceFile:attr(node,'sourceFile')??'',prompt:bool('prompt',true),firstRow:uint(node,'firstRow','',1),
    fileType,characterSet:attr(node,'characterSet'),
    codePage:attr(node,'codePage')===undefined?undefined:uint(node,'codePage'),
    delimited:bool('delimited',true),decimal:attr(node,'decimal')??'.',thousands:attr(node,'thousands')??',',
    tab:bool('tab',true),space:bool('space'),comma:bool('comma'),semicolon:bool('semicolon'),
    consecutive:bool('consecutive'),qualifier,delimiter:attr(node,'delimiter'),
    fields:Object.freeze(fields.map(field=>{
      const type=attr(field,'type')??'general';
      if (!fieldTypes.includes(type)) throw new Error('Invalid textField type');
      return Object.freeze({type,position:uint(field,'position','',0)});
    })),
  });
}
type Settings=ReturnType<typeof readTextSettings>;
type Connection={connectionId:number;deleted:boolean;conflictingTextEncodings?:readonly string[];textImport?:Settings};
type Book={connections:readonly Connection[];properties:{dateSystem:XlsxDateSystem}};

function charset(settings:Pick<Settings,'codePage'|'fileType'|'characterSet'>) {
  if (settings.characterSet!==undefined) return settings.characterSet;
  if (settings.codePage!==undefined) {
    const aliases:Record<number,string>={65001:'utf-8',1200:'utf-16le',1201:'utf-16be',936:'gbk',950:'big5',
      932:'shift_jis',949:'euc-kr',54936:'gb18030',20127:'us-ascii',28591:'iso-8859-1'};
    return aliases[settings.codePage]??'windows-'+settings.codePage;
  }
  if (settings.fileType==='win') return 'windows-1252';
  if (settings.fileType==='lin') return 'utf-8';
  if (settings.fileType==='mac') return 'macintosh';
  throw new Error('Specify a supported characterSet for this text connection');
}

export function setTextEncoding(node:Element|undefined,encoding:unknown,strict:boolean) {
  if (!node) throw new Error('Connection has no textPr');
  const entries=isObject(encoding)?Object.entries(encoding):[];
  const entry=entries[0];
  if (!entry || entries.length!==1) throw new TypeError('Choose exactly one text encoding');
  const [key,value]=entry;
  if (!selectorKeys.includes(key)) throw new TypeError('Invalid text encoding selector');
  if (key==='codePage') {
    if (strict || typeof value!=='number' || !Number.isInteger(value) || value<0 || value>0xffff_ffff)
      throw new RangeError('Invalid or unsupported codePage for this profile');
  } else if (typeof value!=='string' || !value.trim() || key==='fileType'&&!origins.includes(value)) {
    throw new TypeError('Invalid text encoding');
  }
  else if (key==='characterSet') new TextDecoder(value,{fatal:true});
  for (const k of selectorKeys) setOoxmlAttribute(node,ooxmlName('',k,''),k===key?String(value):undefined);
}

// Quote handling runs across logical records. Never treat a quoted newline as
// a row separator or collapse an explicitly quoted empty field.
function rowsOf(input:string,settings:Settings) {
  const rows:string[][]=[];
  let count=0, row:string[]=[];
  function emit(value:string) {
    if (++count>maxCells || row.length>=16384) throw new RangeError('Text import exceeds the cell limit');
    row.push(value);
  }
  function finish() { rows.push(row);row=[] }
  const text=input.replace(/\r\n?/gu,'\n');
  if (!text) return rows;
  if (!settings.delimited) {
    const starts=settings.fields.map(item=>item.position);
    if (!starts.length) starts.push(0);
    if (starts.some((start,i)=>i>0&&start<=itemAt(starts, i-1))) throw new Error('Invalid fixed-width field positions');
    let cursor=0;
    while (cursor<text.length) {
      const end=text.indexOf('\n',cursor);
      const line=Array.from(text.slice(cursor,end<0?undefined:end));
      starts.forEach((start,i)=>emit(line.slice(start,starts[i+1]).join('')));
      finish();
      if (end<0) break;
      cursor=end+1;
    }
    return rows;
  }
  const separators=new Set<string>();
  if (settings.delimiter!==undefined) {
    if (Array.from(settings.delimiter).length!==1 || /[\r\n]/u.test(settings.delimiter))
      throw new Error('Invalid textPr delimiter');
    separators.add(settings.delimiter);
  }
  if (settings.tab) separators.add('\t');
  if (settings.space) separators.add(' ');
  if (settings.comma) separators.add(',');
  if (settings.semicolon) separators.add(';');
  const quote=settings.qualifier==='none'?'':settings.qualifier==='singleQuote'?"'":'"';
  if (separators.has(quote)) throw new Error('Conflicting delimiter and qualifier');
  let value='',quoted=false,closed=false,previousSeparator=false;
  for (const c of text) {
    if (quoted) {
      if (c===quote) { quoted=false;closed=true }
      else value+=c;
    } else if (c==='\n' || separators.has(c)) {
      if (c==='\n'||!previousSeparator||!settings.consecutive) emit(value);
      if (c==='\n') finish();
      previousSeparator=c!=='\n';closed=false;value='';
    } else {
      previousSeparator=false;
      if (closed&&c===quote) { value+=c;quoted=true;closed=false }
      else if (closed) throw new Error('Unexpected character after quoted field');
      else if (c===quote&&!value) quoted=true;
      else value+=c;
    }
  }
  if (quoted) throw new Error('Unclosed quoted field');
  if (!text.endsWith('\n')) { emit(value);finish() }
  return rows;
}

function general(raw:string,settings:Settings):Scalar {
  if (/^(true|false)$/iu.test(raw)) return raw.toLowerCase()==='true';
  const {decimal,thousands}=settings;
  if (decimal===thousands || decimal.length!==1 || thousands.length>1) return raw;
  const match=/^([+-]?)(.*?)([eE][+-]?\d+)?$/u.exec(raw.trim());
  if (!match) return raw;
  const [whole='',fraction,...extra]=(match[2]??'').split(decimal);
  if (extra.length || fraction!==undefined&&!/^\d+$/u.test(fraction)) return raw;
  const groups=thousands?whole.split(thousands):[whole];
  if (groups.length>1 && (itemAt(groups, 0).length>3 || groups.slice(1).some(v=>!/^\d{3}$/u.test(v)))) return raw;
  const digits=groups.join('');
  if (!/^(?:0|[1-9]\d*)$/u.test(digits) || digits.length+(fraction?.length??0)>15) return raw;
  const result=Number(match[1]+digits+(fraction?'.'+fraction:'')+(match[3]??''));
  return Number.isFinite(result)?result:raw;
}

function dateValue(raw:string,type:string,dateSystem:XlsxDateSystem):Scalar {
  const parts=raw.trim().split(/[/.-]/u);
  if (parts.length!==3 || !parts.every(p=>/^\d{1,4}$/u.test(p))) return raw;
  // Ambiguous era years require a calendar. Preserve the source text.
  if (type==='EMD' || parts[type.indexOf('Y')]?.length!==4) return raw;
  const part=(k:string)=>Number(parts[type.indexOf(k)]);
  try { return xlsxDateTimeToSerial({year:part('Y'),month:part('M'),day:part('D')},dateSystem) }
  catch { return raw }
}

export function planTextConnectionImport(workbook:Book,request:{connectionId:number;name:string;base64:string}) {
  const connection=workbook.connections.find(c=>c.connectionId===request.connectionId);
  const settings=connection?.textImport;
  if (!connection || connection.deleted || !settings) throw new Error('No active text connection');
  if (connection.conflictingTextEncodings) throw new Error('Conflicting text encodings, correct the connection before importing');
  const {base64,name}=request;
  if (typeof name!=='string'||!name.trim()) throw new TypeError('Missing import worksheet name');
  if (typeof base64!=='string'||base64.length>12*1024*1024 ||
      base64.length%4 || !/^[a-zA-Z0-9+/]*={0,2}$/u.test(base64))
    throw new TypeError('Invalid or oversized local text input');
  const decoder=new TextDecoder(charset(settings),{fatal:true});
  const raw=rowsOf(decoder.decode(Buffer.from(base64,'base64')),settings).slice(Math.max(0,settings.firstRow-1));
  if (!raw.length) return {values:[],commands:[]};
  const width=raw.reduce((max,r)=>Math.max(max,r.length),0);
  if (width*raw.length>maxCells) throw new RangeError('Text import exceeds the cell limit');
  const columns=Array.from({length:width},(_,i)=>({index:i,type:settings.fields[i]?.type??'general'}))
    .filter(c=>c.type!=='skip');
  if (!columns.length) return {values:[],commands:[]};
  const dates=new Set<number>();
  const values=raw.map(row=>columns.map(({type,index},out)=>{
    const value=row[index];
    if (!value) return null;
    if (type==='text') return value;
    if (type==='general') return general(value,settings);
    const parsed=dateValue(value,type,workbook.properties.dateSystem);
    if (typeof parsed==='number') dates.add(out+1);
    return parsed;
  }));
  const ranges=[...dates].map(col=>sheetColumn(col)+'1:'+sheetColumn(col)+values.length);
  const sourceSha256=createHash('sha256').update(JSON.stringify(values)).digest('hex');
  const command={kind:'workbook.importDelimitedSheet',name,values,expectedColumns:columns.length,sourceSha256,
    ...(ranges.length&&{dateFormat:{ranges,numberFormat:'yyyy-mm-dd'}})};
  return {values,encoding:decoder.encoding,commands:[command]};
}
