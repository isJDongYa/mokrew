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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import {basename,extname} from 'node:path';
import {record} from '@mokrew/contracts/schema';
import {readWorkbookAst} from './xlsx-read.js';

type Fields=Record<string,unknown>;
type Workbook={id:string;name:string;path:string;version:string};

// Keep the workbook isolated. Only the selected values, never its formulas,
// external connections or workbook path, become the document's recipient list.
export async function readRecipientWorksheet(source:Workbook, request:Fields, project:(query:Fields)=>Promise<unknown>){
  if(request.version!==undefined && request.version!==source.version)throw new Error('源工作簿已变更，请重新选择。');
  const read=async (selector:Fields): Promise<Fields> => (await readWorkbookAst({xlsx:selector},source,project)).xlsx;
  async function* items(selector:Fields){
    let cursor:unknown;
    do {
      const page=await read({...selector,limit:100,cursor});
      if(!isList(page.items))throw new Error('无法读取工作表。');
      for(const item of page.items)yield record(item);
      cursor=page.nextCursor;
    }while(cursor);
  }
  const sheets:{id:string;name:string}[]=[];
  for await(const sheet of items({scope:'overview'})){
    if(sheet.kind==='worksheet' && sheet.state!=='hidden' && sheet.state!=='veryHidden')
      sheets.push({id:String(sheet.id),name:String(sheet.name)});
  }
  if(!sheets.length)throw new Error('请选择包含可见工作表的工作簿。');
  if(request.sheetId===undefined)return {version:source.version,sheets};
  const sheet=sheets.find(item=>item.id===request.sheetId);
  if(!sheet || request.version===undefined)throw new Error('请选择当前工作簿中的工作表。');
  const rows=new Map<number,Map<number,string>>();
  let left=Infinity,right=-Infinity,bytes=0;
  for await(const cell of items({scope:'range',sheetId:sheet.id,range:'A:XFD'})){
    // Overview pages clip long cell values. Re-read that cell individually.
    const full=cell.valueLength!==undefined || String(cell.formattedValue??'').length>=240
      ? record((await read({scope:'cell',sheetId:sheet.id,cell:cell.reference})).cell) : cell;
    if(full.valueKind==='error' || full.calculationIssue || full.cellImage)
      throw new Error('收件人表中包含无法使用的单元格 '+String(cell.reference));
    const value=String(full.formattedValue??full.value??'');
    if(!value.length)continue;
    const r=Number(cell.row),c=Number(cell.column);
    left=Math.min(left,c);right=Math.max(right,c);
    if(right-left>=64)throw new Error('收件人工作表最多支持 64 列。');
    const row=rows.get(r)??new Map<number,string>();
    row.set(c,value);
    rows.set(r,row);
    bytes+=Buffer.byteLength(value);
    if(rows.size>10001 || bytes>4*1024*1024)throw new Error('收件人表超过 10000 行或 4 MiB。');
  }
  if(rows.size<2)throw new Error('请在工作表中添加列名和至少一条收件人记录。');
  const fields=(row:Map<number,string>)=>Array.from({length:right-left+1},(_,i)=>row.get(i+left)??'');
  const data=[...rows.entries()].sort(([a],[b])=>a-b).map(([,row])=>fields(row));
  const columns=itemAt(data, 0).map(value=>value.trim());
  if(columns.some(name=>!name) || new Set(columns.map(name=>name.toLowerCase())).size!==columns.length)
    throw new Error('第一行必须为不重复的列名。');
  const csv=data.map(row=>row.map(value=>'"'+value.replaceAll('"','""')+'"').join(',')).join('\r\n');
  if(Buffer.byteLength(csv)>4*1024*1024)throw new Error('收件人数据超过 4 MiB。');
  return {sourceName:basename(source.name,extname(source.name)).slice(0,220)+'.csv',sheet:sheet.name,
    columns,count:data.length-1,dataBase64:Buffer.from(csv).toString('base64')};
}
