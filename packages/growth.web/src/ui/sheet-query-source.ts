import {sheetRange} from '@mokrew/document/sheet-layout';
import {readDelimited,decodeDelimited,coerceDelimited} from './sheet-csv-import.js';
import {transformQuery,type QueryStep,type QueryMatrix} from './sheet-query-plan.js';

export type QuerySource={
  version:1;kind:'text'|'workbook'|'range'|'folder';name:string;
  sheet?:string;range?:string;files?:{file:string;sheet:string}[];
  header:number;columns:number[];encoding:string;delimiter:string;skipErrors?:boolean;
  steps:QueryStep[];listFiles?:boolean;
};
const safeName=(v:unknown):v is string=>typeof v==='string'&&v.length>0&&v.length<=255&&!/[\\/\u0000-\u001f]/u.test(v);
const encodings=['auto','utf-8','utf-16le','utf-16be','gb18030','big5','windows-1252'];
export function parseQuerySource(text:string):QuerySource{
  if(text.length>65536)throw Error('查询设置过长。');
  const q=JSON.parse(text) as QuerySource;
  if(q?.version!==1||!['range','folder','text','workbook'].includes(q.kind)||!safeName(q.name)||
    !Number.isSafeInteger(q.header)||q.header<1||q.header>50000||
    !Array.isArray(q.columns)||!q.columns.length||q.columns.length>16384||
    q.columns.some(i=>!Number.isSafeInteger(i)||i<0||i>=16384)||new Set(q.columns).size!==q.columns.length||
    !Array.isArray(q.steps)||q.steps.length>256||!encodings.includes(q.encoding)||
    !(q.delimiter==='auto'||typeof q.delimiter==='string'&&q.delimiter.length===1)||
    q.kind==='range'&&(!safeName(q.sheet)||!q.range||!sheetRange(q.range)||sheetRange(q.range)?.sheet)||
    q.kind==='workbook'&&!safeName(q.sheet)||
    q.kind==='folder'&&(!Array.isArray(q.files)||!q.files.length||q.files.length>32||
      q.files.some(s=>!safeName(s.file)||!safeName(s.sheet)))||
    q.skipErrors!==undefined&&typeof q.skipErrors!=='boolean'||q.listFiles!==undefined&&typeof q.listFiles!=='boolean')
    throw Error('无法读取本地查询设置，已保留工作表中的数据。');
  return q;
}

export function textMatrix(base64:string,file:string,encoding:string,delimiter:string):QueryMatrix{
  if(base64.length>7_000_000)throw Error('文本文件不能超过 5 MiB。');
  const bytes=Uint8Array.from(atob(base64),c=>c.charCodeAt(0));
  let text;
  try{text=decodeDelimited(bytes,encoding)}
  catch(e){if(encoding!=='auto')throw e;text=decodeDelimited(bytes,'gb18030')}
  if(delimiter==='auto'){
    const first=text.split(/[\r\n]/u,1)[0]!.replace(/"(?:[^"]|"")*"/gu,'');
    const separators=/\.csv$/iu.test(file)?[',','\t',';','|']:['\t',',',';','|'];
    delimiter=separators.sort((a,b)=>first.split(b).length-first.split(a).length)[0]!;
  }
  return readDelimited(text,delimiter,'"').map(row=>row.map(v=>coerceDelimited(v,'auto','1900')));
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
  if(q.listFiles)return [['名称','扩展名'],...q.files!.map(f=>[f.file,f.file.split('.').at(-1)!])];
  for(const {file,sheet} of q.files!){
    try{
      const [names,...values]=sourceRows(await load(file,sheet),q);
      if(!names||!values.length)throw Error('缺少数据。');
      if(!result.length){
        let key='源名称';
        while(names.includes(key))key+='_';
        result.push([key,...names]);
      }
      const order=result[0]!.slice(1).map(name=>names.indexOf(String(name)));
      if(names.length!==order.length||order.some(i=>i<0))throw Error('各文件字段不一致。');
      if((result.length+values.length)*result[0]!.length>50000)throw new RangeError('合并结果超过 50,000 个单元格。');
      for(const row of values)result.push([file,...order.map(i=>row[i]??null)]);
    }catch(e){
      if(!q.skipErrors||e instanceof RangeError)throw Error(file+' · '+(e as Error).message);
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
