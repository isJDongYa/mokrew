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
import { isList } from '../spreadsheet/array.js';
import { localSourceKind, validateLocalQueryUpdate, type LocalSourceKind } from '../spreadsheet/localQuery.js';
import { isAbsolute } from 'node:path';
import { delimitedTarget } from './delimitedTarget.js';
import { parseXlsxCellRangeReference, formatXlsxCellReference } from '../spreadsheet/cellReference.js';

type Field = { id:number; name?:string; tableColumnId?:number; dataBound:boolean; rowNumbers:boolean;
  fillFormulas:boolean; clipped:boolean };
type Query = {localSpec?:string;partPath:string; sourcePart:string; name:string; connectionId:number; disableRefresh:boolean;
  backgroundRefresh:boolean; refreshOnLoad:boolean; fields:readonly Field[]};
type Connection = {localSpec?:string;connectionId:number; name:string; deleted:boolean; background:boolean; refreshOnLoad:boolean;
  saveData:boolean; keepAlive:boolean};
type External = {id:string;pathMissing?:boolean;partPath:string;kind?:string;relationshipId:string;sheetNames:readonly string[];
  extensions?: readonly import('../spreadsheet/sourceExtensionHost.js').SourceFeature[];
  cache?:{definedNames:readonly {name:string;sheetId?:number}[];values:number;unresolvedCells:number}};
export type DataSources = {advancedData?:{queryTables?:readonly Query[]}; connections?:readonly Connection[];
  externalReferences?:readonly External[]};
type Table = {partPath:string; range:string; headerRowCount:number; totalsRowCount:number; connectionId?:number;
  columns:readonly {id:number; name:string; queryTableFieldId?:number; calculatedColumnFormula?:unknown; xmlColumn?:unknown}[]};
type Grid = Parameters<typeof delimitedTarget>[0];
type GridSheet = NonNullable<ReturnType<Grid['worksheets']['get']>>;
type Source = Omit<Grid,'worksheets'> & {workbook:DataSources; worksheets:ReadonlyMap<string,GridSheet & {tables?:readonly Table[]}>};
type Input = {sheet:string; startCell:string; values:readonly (readonly import('../spreadsheet/spreadsheetTypes.js').XlsxCellValue[])[];
  queryRefresh:{nextSpec?:string;sourceKind?:LocalSourceKind;part:string;connectionId:number;path:string;range:string;fields:string[];sourceSha256?:string}};

// Do not project database strings, credentials, file paths or cached cell contents.
export function *dataSourceMetadata(workbook:DataSources) {
  for(const c of workbook.connections??[])yield {kind:'connection',...(c.localSpec && {localSpec:c.localSpec}),connectionId:c.connectionId,name:c.name,
    deleted:c.deleted,background:c.background,refreshOnLoad:c.refreshOnLoad,saveData:c.saveData,keepAlive:c.keepAlive,
    execution:'blocked',readOnly:true};
  for(const q of workbook.advancedData?.queryTables??[]) {
    yield {kind:'query-table',...(q.localSpec && {localSpec:q.localSpec}),partPath:q.partPath,tablePart:q.sourcePart,connectionId:q.connectionId,name:q.name,
      disableRefresh:q.disableRefresh,background:q.backgroundRefresh,refreshOnLoad:q.refreshOnLoad,
      fields:q.fields.length,readOnly:true};
    for(const field of q.fields)yield {kind:'query-field',partPath:q.partPath,...field,readOnly:true};
  }
  for(const [index,item] of (workbook.externalReferences??[]).entries()) {
    yield {kind:'external-reference',externalReferenceId:item.id,linkIndex:index+1,partPath:item.partPath,
      relationshipId:item.relationshipId,sourceType:item.kind,...(item.pathMissing?{pathMissing:true}:{}),policy:'inert-no-auto-refresh',sheets:item.sheetNames.length,
      cachedValues:item.cache?.values,unresolvedCells:item.cache?.unresolvedCells,readOnly:true};
    for(const feature of item.extensions??[])yield {...feature,partPath:item.partPath,externalReferenceId:item.id,
      readOnly:true,execution:'blocked',network:false};
    for(const [sheetId,name] of item.sheetNames.entries())yield {kind:'external-sheet',partPath:item.partPath,
      sheetId,name,readOnly:true};
    for(const name of item.cache?.definedNames??[])yield {kind:'external-name',partPath:item.partPath,
      name:name.name,sheetId:name.sheetId,readOnly:true};
  }
}

// P1 §18.12. A selected local snapshot can replace data-bound rows without
// executing the stored provider, changing connection details or editing headers.
export function projectQueryRefresh<T extends Input>(ast:Source,input:T) {
  const src=input.queryRefresh;
  const kind=src?.sourceKind===undefined?'text':src.sourceKind;
  const path=src?.path;
  const local=typeof path==='string' && isAbsolute(path) && !/[\u0000\r\n]|^[/\\]{2}/u.test(path);
  if(kind==='text' ? !local||!/\.(?:csv|tsv|txt)$/iu.test(path)
      :kind==='workbook' ? !local||!/\.(?:xlsx|xlsm|xltx|xltm)$/iu.test(path)
      :kind==='folder' ? !local
      :kind==='range' ? path!=='' : true)
    throw new Error('请选择已授权的本地文本文件、工作簿、文件夹或同簿区域。');
  const query=ast.workbook.advancedData?.queryTables?.find(item=>item.partPath===src.part);
  const sheet=ast.worksheets.get(input.sheet);
  const table=sheet?.tables?.find(t=>t.partPath===query?.sourcePart);
  const connection=ast.workbook.connections?.find(c=>c.connectionId===src.connectionId);
  if(!sheet||!query||!table||!connection||connection.deleted||query.connectionId!==src.connectionId||
      table.connectionId&&table.connectionId!==query.connectionId)
    throw new Error('查询、表或连接已变更，请重新选择来源。');
  if (query.localSpec!==connection.localSpec || query.localSpec && localSourceKind(query.localSpec)!==kind)
    throw new Error('本地查询类型或连接已变更，请重新选择来源。');
  if(src.nextSpec!==undefined)validateLocalQueryUpdate(query.localSpec,src.nextSpec);
  if(query.disableRefresh)throw new Error('此查询已禁用刷新。');
  const box=parseXlsxCellRangeReference(table.range);
  const body=box.start.row+table.headerRowCount;
  const last=box.end.row-table.totalsRowCount;
  const width=table.columns.length;
  if(table.range!==src.range||table.headerRowCount!==1||input.startCell!==formatXlsxCellReference({row:body,column:box.start.column})||
      input.values.length!==last-body+1||input.values.some(row=>row.length!==width))
    throw new Error('来源大小与查询结果范围不一致，已保留原数据。');
  const headers=src.fields;
  if(!isList(headers)||headers.length!==width||headers.some(v=>typeof v!=='string'||!v.trim())||
      new Set(headers).size!==width||query.fields.length!==width)
    throw new Error('来源字段缺失、重复或与查询不一致。');
  const indexes=new Map(headers.map((label,i)=>[label,i]));
  const byColumn=new Map(query.fields.filter(f=>f.tableColumnId).map(f=>[f.tableColumnId,f]));
  const byId=new Map(query.fields.map(f=>[f.id,f]));
  const order=table.columns.map(column=>{
    const field=byColumn.get(column.id)??(column.queryTableFieldId?byId.get(column.queryTableFieldId):undefined);
    if(!field||!field.dataBound||field.rowNumbers||field.fillFormulas||field.clipped||column.calculatedColumnFormula||column.xmlColumn||
        field.tableColumnId&&field.tableColumnId!==column.id||column.queryTableFieldId&&column.queryTableFieldId!==field.id)
      throw new Error('查询含未绑定、计算或映射列，无法安全覆盖。');
    const index=indexes.get(field.name??column.name);
    if(index===undefined)throw new Error('来源中缺少查询字段 '+(field.name??column.name));
    return index;
  });
  if(new Set(order).size!==width||byId.size!==width)throw new Error('查询字段与表列无法一一匹配。');
  delimitedTarget(ast,{sheetId:input.sheet,startCell:input.startCell,rowCount:input.values.length,columnCount:width});
  if(sheet.cells.some(c=>c.row>=body&&c.row<=last&&c.column>=box.start.column&&c.column<=box.end.column&&c.formula))
    throw new Error('查询范围内存在公式，已保留原数据。');
  return {...input,values:input.values.map(row=>order.map(index=>row[index]))};
}
