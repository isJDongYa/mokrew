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
import { errorText } from '@mokrew/contracts/schema';
import { itemAt } from '@mokrew/contracts/field-values';
import { isSheetRecord, isSheetList, isStringList, isNumberList } from './sheet-inputs.js';
import { decodeBase64 } from '@mokrew/workbench/ui/values';
import {parseSheetDateEntry,sheetDateOrders,type SheetDateOrder} from './sheet-date-entry.js';
import {sheetRange} from '@mokrew/document/sheet-layout';
import {readDelimited,decodeDelimited,coerceDelimited} from './sheet-csv-import.js';
import {transformQuery,type QueryStep,type QueryMatrix} from './sheet-query-plan.js';

export type TextColumn='auto'|'text'|'skip'|SheetDateOrder;
export type TextOptions={quote:string;collapse:boolean;delimiters:string[];breaks:number[];fixed:boolean;trailingMinus:boolean;types:TextColumn[]};
export type QuerySource={
  version:1;kind:'text'|'workbook'|'range'|'folder';name:string;
  sheet?:string;range?:string;files?:{file:string;sheet:string}[];
  header:number;columns:number[];encoding:string;delimiter:string;skipErrors?:boolean;
  steps:QueryStep[];listFiles?:boolean;sample?:boolean;textOptions?:TextOptions;
};
const safeName=(v:unknown):v is string=>typeof v==='string'&&v.length>0&&v.length<=255&&!/[\\/\u0000-\u001f]/u.test(v);
const encodings=['auto','utf-8','utf-16le','utf-16be','gb18030','big5','windows-1252'];
function isStep(value:unknown): value is QueryStep {
  if(!isSheetRecord(value))return false;
  const column=typeof value.column==='string',name=typeof value.name==='string';
  const oneOf=(item:unknown,...choices:string[])=>typeof item==='string'&&choices.includes(item);
  switch(value.kind) {
    case 'type':return column&&oneOf(value.type,'text','number','integer','boolean','date');
    case 'rename':case 'copy':return column&&name;
    case 'move':return column&&oneOf(value.to,'first','left','right','last');
    case 'remove':case 'keep':case 'unique':return isStringList(value.columns);
    case 'sort':return column&&typeof value.descending==='boolean';
    case 'filter':return column&&oneOf(value.test,'contains','equals','different','empty','nonempty','above','below')&&typeof value.value==='string';
    case 'replace':return column&&typeof value.find==='string'&&typeof value.replacement==='string';
    case 'rows':return oneOf(value.action,'keepTop','keepBottom','removeTop','removeBottom')&&typeof value.count==='number';
    case 'nonempty':case 'promote':case 'demote':case 'transpose':return true;
    case 'fill':return column&&oneOf(value.direction,'up','down');
    case 'format':return column&&oneOf(value.style,'trim','lower','upper');
    case 'split':return column&&typeof value.delimiter==='string';
    case 'merge':return isStringList(value.columns)&&typeof value.delimiter==='string'&&name;
    case 'calculate':return column&&typeof value.other==='string'&&oneOf(value.op,'+','-','*','/')&&name;
    case 'condition':return column&&typeof value.equals==='string'&&typeof value.yes==='string'&&typeof value.no==='string'&&name;
    case 'group':return column&&typeof value.by==='string'&&oneOf(value.op,'count','sum','average','max','min')&&name;
    case 'unpivot':return isStringList(value.columns)&&typeof value.attribute==='string'&&typeof value.value==='string';
    case 'pivot':return column&&typeof value.value==='string';
    default:return false;
  }
}

function isQuerySource(q:unknown): q is QuerySource {
  if (!isSheetRecord(q) || q.version!==1 || (q.kind!=='range' && q.kind!=='folder' && q.kind!=='text' && q.kind!=='workbook')
    || !safeName(q.name) || typeof q.header!=='number' || !Number.isSafeInteger(q.header) || q.header<1 || q.header>50000
    || !isNumberList(q.columns) || !q.columns.length || q.columns.length>16384
    || q.columns.some(i=>!Number.isSafeInteger(i)||i<0||i>=16384) || new Set(q.columns).size!==q.columns.length
    || !isSheetList(q.steps) || q.steps.length>256 || !q.steps.every(isStep)
    || typeof q.encoding!=='string' || !encodings.includes(q.encoding)
    || typeof q.delimiter!=='string' || q.delimiter!=='auto' && q.delimiter.length!==1
    || q.sheet!==undefined&&typeof q.sheet!=='string' || q.range!==undefined&&typeof q.range!=='string'
    || q.kind==='range'&&(!safeName(q.sheet)||!q.range||!sheetRange(q.range)||sheetRange(q.range)?.sheet)
    || q.kind==='workbook'&&!safeName(q.sheet)
    || q.files!==undefined&&(!isSheetList(q.files)||!q.files.every(s=>isSheetRecord(s)&&safeName(s.file)&&safeName(s.sheet)))
    || q.kind==='folder'&&(!q.files?.length||q.files.length>32)
    || q.sample!==undefined&&(q.sample!==true||q.kind!=='folder'||q.files?.length!==1||q.listFiles===true)
    || q.skipErrors!==undefined&&typeof q.skipErrors!=='boolean'||q.listFiles!==undefined&&typeof q.listFiles!=='boolean')return false;
  if(q.textOptions!==undefined){
    if(q.kind!=='text')throw Error('文本选项与来源类型不匹配。');
    checkText(q.textOptions);
  }
  return true;
}

export function parseQuerySource(text:string):QuerySource{
  if(text.length>65536)throw Error('查询设置过长。');
  const q: unknown=JSON.parse(text);
  if(!isQuerySource(q))throw Error('无法读取本地查询设置，已保留工作表中的数据。');
  return q;
}

export function textMatrix(base64:string,file:string,encoding:string,delimiter:string,plain=false):QueryMatrix{
  const text=decodeQueryText(base64,encoding);
  if(delimiter==='auto'){
    const first=itemAt(text.split(/[\r\n]/u,1), 0).replace(/"(?:[^"]|"")*"/gu,'');
    const separators=/\.csv$/iu.test(file)?[',','\t',';','|']:['\t',',',';','|'];
    delimiter=itemAt(separators.sort((a,b)=>first.split(b).length-first.split(a).length), 0);
  }
  return readDelimited(text,delimiter,'"').map(row=>row.map(v=>coerceDelimited(v,plain?'text':'auto','1900')));
}

export function sourceRows(raw:QueryMatrix,q:QuerySource){
  const header=raw[q.header-1];
  if(!header||q.columns.some(i=>i>=header.length))throw Error('来源的标题行或所选列已变更。');
  const names=new Set<string>();
  const labels=q.columns.map(i=>{
    const base=String(header[i]??'').trim()||'Column'+(i+1);
    let name=base;
    for(let j=2;names.has(name.toLowerCase());j++)name=base+'_'+j;
    names.add(name.toLowerCase());
    return name;
  });
  const rows=raw.slice(q.header).map(row=>q.columns.map(i=>row[i]??null));
  return [labels,...rows];
}

// Never build filesystem paths from a workbook. Folder imports are restricted to
// the regular files returned by the user's current local directory selection.
export async function folderRows(q:QuerySource,load:(file:string,sheet:string)=>Promise<QueryMatrix>){
  const result:QueryMatrix=[];
  if(!q.files?.length)return result;
  if(q.sample){
    const sample=itemAt(q.files, 0);
    return sourceRows(await load(sample.file,sample.sheet),q);
  }
  if(q.listFiles)return [['名称','扩展名'],...q.files.map(f=>[f.file,f.file.split('.').at(-1)??f.file])];
  for(const {file,sheet} of q.files){
    try{
      const [names,...values]=sourceRows(await load(file,sheet),q);
      if(!names||!values.length)throw Error('缺少数据。');
      if(!result.length){
        let key='源名称';
        while(names.includes(key))key+='_';
        result.push([key,...names]);
      }
      const order=itemAt(result, 0).slice(1).map(name=>names.indexOf(String(name)));
      if(names.length!==order.length||order.some(i=>i<0))throw Error('各文件字段不一致。');
      if((result.length+values.length)*itemAt(result, 0).length>50000)throw new RangeError('合并结果超过 50,000 个单元格。');
      for(const row of values)result.push([file,...order.map(i=>row[i]??null)]);
    }catch(e){
      if(!q.skipErrors||e instanceof RangeError)throw Error(file+' · '+errorText(e));
    }
  }
  if(!result.length)throw Error('没有可合并的文件。');
  return result;
}

export function checkedQuery(matrix:QueryMatrix,steps:QueryStep[]){
  const result=transformQuery(matrix,steps);
  if(result.length<2||!result[0]?.length||result.length*result[0].length>50000)
    throw Error('至少保留一个字段和一条记录，且查询结果不能超过 50,000 个单元格。');
  return result;
}

function checkText(s:unknown): asserts s is TextOptions {
  if(!isSheetRecord(s)||typeof s.quote!=='string'||!['','"',"'"].includes(s.quote)
    ||typeof s.fixed!=='boolean'||typeof s.trailingMinus!=='boolean'||typeof s.collapse!=='boolean'
    ||!isNumberList(s.breaks)||!isStringList(s.delimiters)||!isStringList(s.types)||
    !s.fixed&&!s.delimiters.length||s.delimiters.length>5||s.breaks.length>=16384||s.types.length>16384||
    s.delimiters.some(c=>c.length!==1||/[\r\n\u0000]/u.test(c)||c===s.quote)||
    s.breaks.some((n,i,breaks)=>!Number.isSafeInteger(n)||n<1||n>32767||n<=(breaks[i-1]??0))||
    s.types.some(type=>!['auto','text','skip',...sheetDateOrders].includes(type)))throw Error('请检查文本列设置、分隔符及文本识别符。');
}
export function connectionRows(source:string,settings:TextOptions,start:number){
  checkText(settings);
  if(!Number.isSafeInteger(start)||start<1||start>50000)throw Error('请检查导入起始行。');
  const text=source.split(/\r\n?|\n/u).slice(start-1).join('\n');
  if(!text.trim())throw Error('所选起始行之后没有数据。');
  if(settings.fixed){
    const lines=text.replace(/\n$/u,'').split('\n');
    if(lines.length*(settings.breaks.length+1)>50000)throw Error('导入范围超过 50,000 个单元格。');
    return lines.map(line=>{
      const chars=Array.from(line);
      return [0,...settings.breaks].map((n,i)=>chars.slice(n,settings.breaks[i]).join('').trim());
    });
  }
  if(settings.delimiters.length===1&&!settings.collapse)return readDelimited(text,itemAt(settings.delimiters, 0),settings.quote);
  // Normalize only separators outside quoted values. Keep escaped quotes
  // and newlines so the CSV reader can validate the original fields.
  const [delimiter]=settings.delimiters;
  if(delimiter===undefined)throw new Error('Invalid delimiter or quote rule');
  let value='',quoted=false,last=false;
  for(let i=0;i<text.length;i++){
    const c=text.charAt(i);
    if(c===settings.quote){
      if(quoted&&text[i+1]===c){value+=c+c;i++;continue}
      quoted=!quoted;
    }
    const separator=!quoted&&settings.delimiters.includes(c);
    if(!separator)value+=c;
    else if(!last||!settings.collapse)value+=delimiter;
    last=separator;
  }
  return readDelimited(value,delimiter,settings.quote);
}
export function connectionMatrix(raw:string[][],settings:TextOptions){
  const selected=(raw[0]??[]).map((_,i)=>i).filter(i=>settings.types[i]!=='skip');
  if(!selected.length)throw Error('请至少保留一列。');
  return raw.map((line,row)=>selected.map(i=>{
    const cell=line[i]??'',type=settings.types[i]??'auto';
    if(!row||type==='text'||type==='skip'||!cell)return cell||null;
    if(type!=='auto')return parseSheetDateEntry(cell,type,'1900')?.value??cell;
    const value=settings.trailingMinus&&/^\d+(?:\.\d+)?-$/u.test(cell)?'-'+cell.slice(0,-1):cell;
    return coerceDelimited(value,'auto','1900');
  }));
}
export function decodeQueryText(base64:string,encoding:string){
  if(base64.length>7_000_000)throw Error('文本文件不能超过 5 MiB。');
  const bytes=decodeBase64(base64);
  try{return decodeDelimited(bytes,encoding)}
  catch(e){if(encoding!=='auto')throw e;return decodeDelimited(bytes,'gb18030')}
}
