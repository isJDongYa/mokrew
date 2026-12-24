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
import { xlsxInlineText } from '../spreadsheet/richText.js';
import { itemAt } from '@mokrew/contracts/field-values';
import {parseXlsxCellRangeReference,formatXlsxCellReference} from '../spreadsheet/cellReference.js';
import {localRangeSource,localSourceKind,queryColumnWidths,validateLocalQueryUpdate} from '../spreadsheet/localQuery.js';
import {applyXlsxWorksheetColumnPropertiesEdits,applyXlsxWorksheetFormatPropertiesEdit} from '../spreadsheet/worksheetDimensionEditor.js';
import {ensureLocalQueryTableStyle} from '../spreadsheet/styleEditor.js';

type Cell={row:number;column:number;formula?:unknown;formulaMembership?:unknown;metadata?:unknown;
  content?: import('../spreadsheet/calculationTypes.js').CellContent};
type Sheet={id:string;name:string;opaqueSource?:boolean;cells:readonly Cell[];
  columnRanges?:readonly {min:number;max:number}[];protection?:{sheet?:boolean};
  tables?:readonly {partPath:string;name:string;connectionId?:number;range:string;headerRowCount:number;totalsRowCount:number;
    columns:readonly {name:string;id:number;queryTableFieldId?:number;xmlColumn?:unknown;calculatedColumnFormula?:unknown}[]}[]};
type Source={worksheets:ReadonlyMap<string,Sheet>;sharedStrings:readonly {text:string}[];
  workbook:{connections?:readonly {connectionId:number;deleted?:boolean;localSpec?:string}[];
    advancedData?:{queryTables?:readonly {sourcePart:string;partPath:string;connectionId:number;localSpec?:string;
      fields:readonly {id:number;name?:string;tableColumnId?:number;dataBound:boolean}[]}[];
      pivotCacheDefinitions?:readonly {source:{connectionId?:number;name?:string;sheet?:string;reference?:string}}[]}}};
type Release={confirmed?:boolean;part:string;connectionId:number;range:string;spec:string};
type Area=ReturnType<typeof parseXlsxCellRangeReference>;
const contains=({start,end}:Area,c:Cell)=>c.row>=start.row&&c.row<=end.row&&c.column>=start.column&&c.column<=end.column;
const overlaps=(a:Area,b:Area)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;
function dimensions({start,end}:Area){
  const rows=end.row-start.row+1,columns=end.column-start.column+1;
  if(rows<2||columns<1||rows*columns>50000)throw RangeError('查询输出范围无效或超出 50,000 个单元格。');
  return {rows,columns};
}
function scalar(ast:Source,{content}:Cell){
  if(content?.kind==='sharedString' && content.index!==undefined)return ast.sharedStrings[content.index]?.text;
  if(content?.kind==='inlineString')return xlsxInlineText(content.value);
  return content && 'value' in content ? content.value : undefined;
}

// A release removes a query *output*. The recipe and the connection identity
// survive. Only the exact owned rectangle can become a candidate grid clear.
export function queryOutputClear(ast:Source,sheetId:string,release:Release){
  if(release?.confirmed!==true)throw Error('请先确认删除原查询输出。');
  const {part,connectionId,spec,range}=release;
  const sheet=ast.worksheets.get(sheetId),{connections,advancedData}=ast.workbook;
  const query=advancedData?.queryTables?.find(item=>item.partPath===part);
  const table=sheet?.tables?.find(item=>item.partPath===query?.sourcePart);
  const connection=connections?.find(item=>item.connectionId===connectionId);
  if(!sheet||sheet.opaqueSource||!table||!query||!connection||connection.deleted||!localSourceKind(spec)
    ||!query.localSpec||query.localSpec!==connection.localSpec||query.connectionId!==connectionId
    ||table.connectionId!==connectionId||table.range!==range||table.headerRowCount!==1||table.totalsRowCount!==0)
    throw Error('原查询表、连接或范围已变更，请重新检查。');
  if(spec!==query.localSpec)validateLocalQueryUpdate(query.localSpec,spec);
  if(sheet.protection?.sheet)throw Error('原查询所在工作表已保护。');
  const box=parseXlsxCellRangeReference(range),{rows,columns}=dimensions(box);
  if(columns!==table.columns.length||query.fields.length!==columns)
    throw Error('原查询表的列数已变更。');
  const headers=new Map<number,unknown>();
  for(const c of sheet.cells)if(contains(box,c)){
    if(c.formula||c.formulaMembership||c.metadata)throw Error('原查询区域含公式或元数据，无法安全清除。');
    if(c.row===box.start.row)headers.set(c.column,scalar(ast,c));
  }
  const fields=new Map(query.fields.map(field=>[field.id,field]));
  for(const [index,column] of table.columns.entries()){
    const field=column.queryTableFieldId===undefined ? undefined : fields.get(column.queryTableFieldId);
    if(!field?.dataBound||field.tableColumnId!==column.id||field.name!==column.name||column.xmlColumn
      ||column.calculatedColumnFormula||headers.get(box.start.column+index)!==column.name)
      throw Error('原查询字段或标题已变更，无法安全清除。');
  }
  const sameSheet=(name?:string)=>name?.toLowerCase()===sheet.name.toLowerCase();
  const sameTable=(name?:string)=>name?.toLowerCase()===table.name.toLowerCase();
  for(const item of connections??[]){
    if(item.connectionId===connectionId)continue;
    const source=localRangeSource(item.localSpec);
    if(!source)continue;
    if(sameTable(source.name)||sameSheet(source.sheet)&&(!source.range||overlaps(box,parseXlsxCellRangeReference(source.range))))
      throw Error('此查询输出仍被其他本地查询引用。');
  }
  for(const {source} of advancedData?.pivotCacheDefinitions??[]){
    if(source.connectionId===connectionId||sameTable(source.name)||
       sameSheet(source.sheet)&&(!source.reference||overlaps(box,parseXlsxCellRangeReference(source.reference))))
      throw Error('此查询输出仍被数据透视缓存引用。');
  }
  return {kind:'sheet.setRange' as const,sheet:sheetId,startCell:formatXlsxCellReference(box.start),
    values:Array.from({length:rows},()=>Array<null>(columns).fill(null))};
}

// Fit only otherwise unused columns. A query must not shrink a user's existing
// column widths or change row heights on a populated destination sheet.
export function layoutQueryOutput(entries:Map<string,Uint8Array>,ast:Source,sheetId:string,range:string,pivot=false,
    report?:unknown[][]) {
  const sheet=ast.worksheets.get(sheetId);
  if (!sheet) throw new Error('Missing XLSX query worksheet');
  const box=parseXlsxCellRangeReference(range),{rows,columns}=dimensions(box);
  const values=Array.from({length:rows},()=>Array<unknown>(columns).fill(null));
  const used=new Set<number>();
  let blank=true;
  for(const c of sheet.cells){
    if(contains(box,c))itemAt(values,c.row-box.start.row)[c.column-box.start.column]=scalar(ast,c);
    else if(c.content||c.formula||c.metadata){blank=false;used.add(c.column)}
  }
  const contents=report??values;
  const edits=(pivot&&contents.every(row=>row.every(value=>value==null))?[]:queryColumnWidths(contents,pivot?28:26)).flatMap((width,index)=>{
    const column=box.start.column+index;
    if(used.has(column)||sheet.columnRanges?.some(r=>column>=r.min&&column<=r.max))return [];
    return [{sheetId,min:column,max:column,width}];
  });
  if(pivot){
    ensureLocalQueryTableStyle(entries,'pivot');
    if(blank&&!sheet.columnRanges?.length)applyXlsxWorksheetFormatPropertiesEdit(entries,
      {sheetId,defaultColumnWidth:9.23076923076923,defaultRowHeight:16.8});
  }
  if(edits.length)applyXlsxWorksheetColumnPropertiesEdits(entries,edits);
}
