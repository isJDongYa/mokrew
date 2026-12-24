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
import { isList } from '../spreadsheet/array.js';
import type { PivotCatalog, PivotTable, PivotCache } from '../spreadsheet/advancedData.js';
import { pivotAttributes } from '../spreadsheet/pivotContentModel.js';
import { ooxmlElement,ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import type { PivotValue, PivotDefinitionEdit, ReportCell } from '../spreadsheet/gridEdits.js';
import type { PivotDataSource, PivotDraft, PivotEditing, PivotRequest, PivotWorkbook } from '../spreadsheet/pivotPlans.js';
import { pivotContext, pivotStructureReference, requirePivot } from '../spreadsheet/pivotPlans.js';
import type { SpreadsheetSnapshot, ToolSheet } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellRangeReference, XlsxCellReference } from '@mokrew/document/opc/ooxml/index';
import { isPivotAggregation, pivotDuplicateCount } from '../spreadsheet/pivotCalculationSettings.js';
import { pivotDateValue } from './pivotDates.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { dataToolContext } from './dataToolsView.js';
import { assertPivotWrites, pivotLocked } from './protectionView.js';
import { xlsxPivotPartPaths } from '../spreadsheet/pivotDefinitionEditor.js';
import { formatXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';
import { evaluateNumericAggregate } from '../spreadsheet/formulaCalculation.js';
import { localSourceKind } from '../spreadsheet/localQuery.js';

const ref=(row: number,column: number)=>formatXlsxCellReference({row,column});
const overlap=(a: XlsxCellRangeReference,b: XlsxCellRangeReference)=>a.start.row<=b.end.row && b.start.row<=a.end.row && a.start.column<=b.end.column && b.start.column<=a.end.column;
const label=(value:string):Extract<PivotValue,{kind:'text'}>=>({kind:'text',value});
const addressValue=(value: PivotValue)=>value.kind==='error' ? value.code : value.kind==='blank'?null:value.value;
export const pivotKey=(value: PivotValue)=>JSON.stringify([value.kind,addressValue(value)]);
const key=pivotKey;
// MS-OI29500 §2.1.752 f. These two values reference adjacent visible items.
export const pivotRelativeBase=(index: number)=>index===1048828?-1:index===1048829?1:0;
const caption=(value: PivotValue)=>value.kind==='blank' ? '(blank)' : addressValue(value);
const collator=new Intl.Collator('und',{numeric:true});
const compare=(a: PivotValue,b: PivotValue)=>a.kind==='number'&&b.kind==='number' ? a.value-b.value
  : collator.compare(String(caption(a)),String(caption(b)));
const sortedValues=(indices: ReadonlyMap<string,PivotValue>)=>[...indices.values()].sort(compare);
export function pivotMembers(records:readonly (readonly PivotValue[])[],index: number) {
  return sortedValues(new Map(records.map(row=>{const item=requirePivot(row[index]);return [key(item),item]})));
}
const axisLabel=(value: PivotValue)=>value.kind==='blank'?label('(blank)'):value.kind==='date'?label(value.value):value;
const functions=new Map<string,[string,string]>([['sum',['Sum','SUM']],['average',['Average','AVERAGE']],['count',['Count','COUNTA']],
  ['countNums',['Count Numbers','COUNT']],['max',['Max','MAX']],['min',['Min','MIN']]]);

function aggregate(values: readonly PivotValue[],operation: string): Extract<PivotValue,{kind:'number'|'error'}> {
  // §2.7.39 defines four distinct duplicate counts and median. Recompute
  // every group and total from its own records, never add partial counts.
  if(isPivotAggregation(operation)){
    if(operation==='median')return aggregate(values,'MEDIAN');
    return {kind:'number',value:pivotDuplicateCount(operation,values.filter(item=>item.kind!=='blank').map(key))};
  }
  if(operation==='COUNTA') return {kind:'number',value:values.filter(item=>item.kind!=='blank').length};
  if(operation!=='COUNT'){
    const error=values.find(item=>item.kind==='error');
    if(error) return error;
  }
  return evaluateNumericAggregate(operation,values.filter(item=>item.kind==='number').map(item=>item.value));
}

// Query pivots consume the approved in-memory projection, never a path stored
// in the workbook. Only one unbound local connection may own this snapshot.
function queryPivotSource(workbook: PivotWorkbook,command: PivotRequest):PivotDataSource {
  const {spec,values,connectionId:requested}=requirePivot(command.querySource);
  if(command.sourceSheetId!==undefined||!localSourceKind(spec))throw Error('本地查询透视表的来源无效。');
  const used=new Set([
    ...(workbook.advancedData?.queryTables??[]).map(q=>q.connectionId),
    ...(workbook.advancedData?.pivotCacheDefinitions??[]).map(c=>c.source.connectionId),
  ]);
  const matches=(workbook.connections??[]).filter(c=>c.localSpec===spec&&!c.deleted&&!used.has(c.connectionId)
    &&(requested===undefined||requested===c.connectionId));
  if(matches.length!==1)throw Error(matches.length?'查询来源匹配多个连接，请先消除歧义。':'找不到可用的本地查询连接。');
  const {connectionId}=requirePivot(matches[0]);
  const range=parseXlsxCellRangeReference(requirePivot(command.range));
  const width=range.end.column,height=range.end.row;
  if(range.start.column!==1||range.start.row!==1||width<2||height<2||width*height>50_000||
      !isList(values)||values.length!==height)
    throw Error('查询范围必须与实际透视表来源大小一致。');
  function value(v:string|number|boolean|null):PivotValue{
    if(v===null)return {kind:'blank'};
    if(typeof v==='boolean')return {kind:'boolean',value:v};
    if(typeof v==='number'&&Number.isFinite(v))return {kind:'number',value:v};
    if(typeof v==='string'&&v.length<=32767&&!/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(v))return label(v);
    throw Error('查询透视表中含有无效单元格。');
  }
  const records=Array.from(values,row=>{
    if(!isList(row)||row.length!==width)throw Error('查询透视表字段数不一致。');
    return Array.from(row,value);
  });
  const headers=requirePivot(records.shift()).map(cell=>{
    if(cell.kind!=='text'||!cell.value.trim()||cell.value.length>255)throw Error('透视表需要有效的文本列名。');
    return cell.value;
  });
  if(new Set(headers.map(s=>s.trim().toLocaleLowerCase('und'))).size!==width)throw Error('查询透视表的字段名不能重复。');
  return {source:{kind:'external',connectionId},range,headers,records};
}

export function captureXlsxPivotSource(ast: SpreadsheetSnapshot,command: PivotRequest): PivotDataSource {
  if(command.querySource!==undefined&&command.sourceTableId!==undefined)throw Error('不能同时指定表格和外部查询。');
  if(command.querySource!==undefined)return queryPivotSource(pivotContext(ast).book,command);
  const input=dataToolContext(ast,{...optionalField('sheetId', command.sourceSheetId),...optionalField('range', command.range)});
  const {sheet:source,range,width,height,value}=input;
  if(height<=1 || width<=1 || width*height>50_000) throw new Error('Choose a pivot source with unique header cells and at least one data row');
  const headers=Array.from({length:width},(_,column)=>{
    const cell=ref(range.start.row,range.start.column+column);
    const name=value(cell);
    if(name.kind!=='text' || !name.value.trim() || name.value.length>255) throw new Error('A pivot field needs a text label: '+cell);
    return name.value;
  });
  if(new Set(headers.map(item=>item.toLocaleLowerCase('und'))).size!==headers.length) throw new Error('Pivot fields must have distinct labels');
  const records:PivotValue[][]=[];
  for(let row=range.start.row+1;row<=range.end.row;row+=1) {
    records.push(headers.map((_,offset)=>{
      const cell=ref(row,range.start.column+offset),raw=value(cell);
      // Keep the actual worksheet calendar when a date becomes a cache member.
      // Number-formatted measures remain numeric unless a date is explicitly stored.
      if (input.cells.get(cell)?.content?.kind==='date'&&raw.kind==='number')
        return pivotDateValue(raw,xlsxCalendarSystem(ast.workbook));
      if(raw.kind==='blank'||raw.kind==='error'||raw.kind==='text'||raw.kind==='number'||raw.kind==='boolean')return raw;
      throw new Error('Unsupported cell value in the pivot cache');
    }));
  }
  let tableName: string | undefined;
  if(command.sourceTableId!==undefined){
    const table=source.tables?.find(t=>t.id===command.sourceTableId);
    const area=table&&parseXlsxCellRangeReference(table.range);
    if(!table||!area||!table.name||table.headerRowCount!==1||area.startCell!==range.startCell||
       area.end.row-table.totalsRowCount!==range.end.row||area.end.column!==range.end.column||
       headers.some((label,i)=>label!==table.columns[i]?.name))throw Error('表格来源已更改，请重新选择带标题的表格。');
    tableName=table.name;
  }
  return {source,range,headers,records,...optionalField('tableName', tableName)};
}

export function planNativeXlsxPivot(ast: SpreadsheetSnapshot,command: PivotRequest,editing?: PivotEditing) {
  const report=calculatePivotPlan(ast,command,editing);
  return {...report,sheet:requirePivot(report.sheet)};
}
function calculatePivotPlan(ast: SpreadsheetSnapshot,command: PivotRequest,editing?: PivotEditing,preview?: PivotDataSource) {
  const {source,range,headers,records,tableName}=preview??editing?.data ?? captureXlsxPivotSource(ast,command);
  const width=headers.length;
  const query=source.kind==='external'&&source.connectionId!==undefined;
  const empty=query&&command.querySource?.blank===true;
  const {rowField=0,columnField=null,valueField=1,subtotal='sum'}=empty?
    {rowField:null,columnField:null,valueField:null}:command;
  const extended=isPivotAggregation(subtotal)&&editing?.table?.dataFields[0]?.aggregationType===subtotal;
  if(!extended&&!functions.has(subtotal)) throw new Error('Unknown pivot value calculation');
  const indices=[rowField,valueField,...(columnField===null ? [] : [columnField])]
    .filter(index=>index!==null||!query);
  // A 2023 data field may summarize the same sourceField used on an
  // axis. The native fallback field is still preserved independently.
  if((extended?rowField===columnField:new Set(indices).size!==indices.length) ||
      indices.some(index=>index===null||!Number.isInteger(index)||index<0||index>=width)) {
    throw new Error('Select different fields for pivot rows, columns, and values');
  }
  const sheet=preview?undefined:pivotContext(ast).sheets.get(requirePivot(command.sheetId,'Pivot destination worksheet cannot be edited'));
  if(!preview&&!sheet || sheet?.opaqueSource || pivotLocked(sheet?.protection)) throw new Error('Pivot destination worksheet cannot be edited');
  const at=parseXlsxCellReference(requirePivot(command.destination));
  const grouping=editing?.grouping;
  const indexSets=headers.map((_,index)=>new Map(records.map(values=>{const item=requirePivot(values[index]);return [key(item),item]})));
  const axis=(index: number)=>{
    const sort=index===rowField?editing?.presentation?.rowSort:editing?.presentation?.columnSort;
    if(grouping?.field!==index) {
      const ordered=sortedValues(requirePivot(indexSets[index]));
      if(sort==='descending')ordered.reverse();
      return ordered;
    }
    const groupItems=new Map(records.map(row=>{
      const value=grouping.label(requirePivot(row[index]));
      return [key(value),value];
    }));
    return [...groupItems.values()].sort((first,second)=>
      (sort==='descending'?-1:1)*(grouping.position(first)-grouping.position(second)));
  };
  // A report filter can remove all records for a member. Show the label only when
  // requested and never reintroduce members explicitly hidden by the row filter.
  if (rowField!==null && editing?.presentation?.showAll && editing.scope && grouping?.field!==rowField) {
    const visible=editing.scope.axisSelections?.get(rowField);
    for (const record of editing.allRows??[]) {
      const value=requirePivot(record[rowField]);
      if (!visible || visible.has(editing.scope.cacheIndex(rowField,value))) requirePivot(indexSets[rowField]).set(key(value),value);
    }
  }
  const rowValues=rowField===null?[]:axis(rowField);
  const colValues=columnField===null ? [] : axis(columnField);
  const [functionName,operation]=extended?[subtotal,subtotal]:requirePivot(functions.get(subtotal));
  const summary=new Map([['sum','求和项'],['average','平均值项'],['count','计数项'],['countNums','数值计数项'],['max','最大值项'],['min','最小值项']]);
  const localized=Boolean(query||tableName||editing?.localized);
  const valueName=valueField===null?undefined:headers[valueField];
  const generatedCaption=localized?summary.get(subtotal)+':'+valueName:
    extended&&editing.table.dataFields[0]?.name||functionName+' of '+valueName;
  const previousMeasure=editing?.table?.dataFields[0];
  const explicitName=editing?.presentation?.valueCaption;
  if(explicitName!==undefined&&(typeof explicitName!=='string'||!explicitName.trim()||explicitName.length>255||
    explicitName!==previousMeasure?.name&&headers.some((h: string)=>h.toLowerCase()===explicitName.trim().toLowerCase())))
    throw new Error('请为值字段填写不与源字段重名的有效名称。');
  const unchanged=previousMeasure?.field===valueField&&previousMeasure?.subtotal===subtotal;
  const fieldCaption=explicitName?.trim()||(unchanged&&previousMeasure.name)||generatedCaption;
  const dataCaption=localized?(headers.includes('值')?'透视值':'值'):(headers.includes('Values') ? 'Pivot values' : 'Values');
  const totalCaption=localized?'总计':'Grand Total';
  const byRow=new Map<string,PivotValue[]>(),byColumn=new Map<string,PivotValue[]>(),byBoth=new Map<string,PivotValue[]>();
  const add=(map: Map<string,PivotValue[]>,k: string,v: PivotValue)=>{ const bucket=map.get(k) ?? []; bucket.push(v); map.set(k,bucket); };
  for(const record of records) {
    const slot=(index: number)=>grouping?.field===index?grouping.label(requirePivot(record[index])):requirePivot(record[index]);
    if(valueField===null)break;
    const r=rowField===null?'':key(slot(rowField)), c=columnField===null ? '' : key(slot(columnField)), value=requirePivot(record[valueField]);
    add(byRow,r,value);add(byColumn,c,value);add(byBoth,r+' '+c,value);
  }
  // A leaf item has no child group to separate. Explicit per-item print breaks retain their spacer.
  const spacing=editing?.presentation?.insertBlankRow && (editing.table.rowAxis.fields.length>1||editing.presentation.insertPageBreak) ? Math.max(0,rowValues.length-1) : 0;
  const placeholder=indices.length===0;
  const rowCount=placeholder?18:rowValues.length+spacing+2+Number(columnField!==null&&rowField!==null);
  const columnCount=placeholder?3:colValues.length+Number(rowField!==null)+Number(valueField!==null||columnField!==null);
  if(at.row+rowCount-1>MAX_XLSX_ROW || at.column+columnCount-1>MAX_XLSX_COLUMN || rowCount*columnCount>50_000) {
    throw new RangeError('The pivot output is too large for the destination');
  }
  const blank:PivotValue={kind:'blank'};
  const measureValues=()=>{
    const index=requirePivot(valueField??undefined);
    return records.map(record=>requirePivot(record[index]));
  };
  const returned: PivotDraft={
    name:editing?.table.name ?? nextPivotName(ast,command.name,localized),cacheId:editing?.table.cacheId ?? nextCacheId(ast),
    ...(query?{queryConnectionId:source.connectionId}:{sourceSheetId:source.id,sourceSheet:source.name,sourceRange:requirePivot(range).reference}),
    ...(tableName?{sourceTableName:tableName}:{}),
    headers,records,shared:editing?.shared??indexSets.map((items,index)=>query || editing || index===rowField || index===columnField ||
      [...items.values()].some(v=>v.kind==='date') ? sortedValues(items) : []),
    rowField,columnField,valueField,subtotal,fieldCaption,dataCaption,sheetId:sheet?.id??command.sheetId??'',
    ...(grouping?{grouping,axisCacheIndexes:{
      ...(rowField===grouping.field?{[rowField]:rowValues.map(grouping.position)}:{}),
      ...(columnField===grouping.field?{[columnField]:colValues.map(grouping.position)}:{}),
    }}:{})
  };
  const filter=editing?.scope;
  if(filter) {
    const members=(field:number,values:PivotValue[])=>values.map(value=>grouping?.field===field?
      grouping.position(value):filter.cacheIndex(field,value));
    returned.axisCacheIndexes={
      ...(rowField===null?{}:{[rowField]:members(rowField,rowValues)}),
      ...(columnField===null?{}:{[columnField]:members(columnField,colValues)}),
    };
    returned.hiddenAxisMembers={};
    returned.unusedAxisMembers={};
    const filteredFields=filter.axisSelections;
    for(const [field,selected] of filteredFields) {
      if(!returned.axisCacheIndexes[field]||field===grouping?.field)continue;
      const drawn=new Set(returned.axisCacheIndexes[field]);
      returned.unusedAxisMembers[field]=[...selected].filter(index=>!drawn.has(index));
      returned.hiddenAxisMembers[field]=Array.from({length:filter.cacheSize(field)},(_,index)=>index)
        .filter(index=>!selected.has(index));
    }
  }
  const presentation=editing?.presentation;
  const axisHeading=presentation?.caption || (rowField===null?'':requirePivot(headers[rowField]));
  // An empty query output is a real report with its own reserved rectangle.
  // Axes and measures can subsequently be added one at a time in either order.
  if(query&&(rowField===null||valueField===null)){
    let layout: PivotValue[][];
    if(placeholder)layout=Array.from({length:18},()=>Array<PivotValue>(3).fill(blank));
    else if(rowField===null&&columnField===null)
      layout=[[label(fieldCaption)],[aggregate(measureValues(),operation)]];
    else if(rowField===null){
      layout=[[...colValues.map(axisLabel),label(totalCaption)],valueField===null?
        Array<PivotValue>(columnCount).fill(blank):[...colValues.map(c=>aggregate(requirePivot(byColumn.get(key(c))),operation)),
          aggregate(measureValues(),operation)]];
    }else{
      layout=[[label(axisHeading),...colValues.map(axisLabel),...(columnField===null?[]:[label(totalCaption)])],
        ...[...rowValues.map(axisLabel),label(totalCaption)].map(v=>[v,...Array<PivotValue>(columnCount-1).fill(blank)])];
    }
    return placePivot(ast,source,sheet,range,at,layout,returned,editing);
  }
  const report:PivotValue[][]=columnField===null ? [[label(axisHeading),label(fieldCaption)]]
    : [[label(fieldCaption),label(requirePivot(headers[columnField])),...colValues.map(()=>blank)],
      [label(axisHeading),...colValues.map(axisLabel),label(totalCaption)]];
  for(const row of rowValues) {
    report.push([axisLabel(row),...colValues.map(column=>{
      const values=byBoth.get(key(row)+' '+key(column));
      return values ? aggregate(values,operation) : blank;
    }),byRow.has(key(row))?aggregate(requirePivot(byRow.get(key(row))),operation):blank]);
  }
  report.push([label(totalCaption),...colValues.map(column=>aggregate(requirePivot(byColumn.get(key(column))),operation)),
    aggregate(measureValues(),operation)]);
  if (presentation && presentation.showDataAs!=='normal') {
    const first=columnField===null?1:2, last=report.length-1, end=columnCount-1;
    const raw=report.map(row=>row.map(v=>v.kind==='number'?v.value:undefined));
    const overall=requirePivot(raw[last]);
    const grand=overall[end]??NaN;
    const {showDataAs:mode,baseField}=presentation;
    const members=returned.axisCacheIndexes?.[baseField];
    const compares=['difference','percent','percentDiff'].includes(mode);
    const relative=compares?pivotRelativeBase(presentation.baseItem):0;
    const baseItem=members&&!relative?members.indexOf(presentation.baseItem):presentation.baseItem;
    const vertical=baseField===rowField;
    const size=(vertical?rowValues:colValues).length;
    if (compares&&!relative&&(!Number.isInteger(baseItem)||baseItem<0||baseItem>=size))
      throw new Error('请选择有效的透视基准项。');
    if(compares)returned.baseItem=baseItem;
    const running=new Map<number,number>();
    for(let i=first;i<=last;i++)for(let j=1;j<=end;j++){
      const row=requirePivot(raw[i]),destination=requirePivot(report[i]);
      const value=row[j];
      if(value===undefined)continue;
      const position=relative?(vertical?i-first:j-1)+relative:baseItem;
      if(relative&&(position<0||position>=size)){destination[j]=blank;continue}
      const base=(vertical?raw[first+position]?.[j]:row[1+position])??NaN;
      const label=vertical?j:i;
      const sum=(running.get(label)??0)+value;
      running.set(label,sum);
      if (['difference','percent','percentDiff','runTotal'].includes(mode)&&(vertical?i===last:j===end)){
        destination[j]=blank; continue;
      }
      const result=mode==='percentOfTotal'?value/grand:mode==='percentOfRow'?value/(row[end]??NaN):
        mode==='percentOfCol'?value/(overall[j]??NaN):mode==='index'?value*grand/((row[end]??NaN)*(overall[j]??NaN)):
        mode==='difference'?value-base:mode==='percent'?value/base:mode==='percentDiff'?(value-base)/base:sum;
      destination[j]=Number.isFinite(result)?{kind:'number',value:result}:{kind:'error',code:'#DIV/0!'};
    }
  }
  if (spacing) {
    const first=columnField===null?1:2;
    const data=report.splice(first,rowValues.length);
    const total=report.pop();
    for (const [index,row] of data.entries()) {
      if (index) report.push(Array<PivotValue>(columnCount).fill(blank));
      report.push(row);
    }
    report.push(requirePivot(total));
  }
  if(presentation?.columnGrandTotals===false)report.pop();
  if(columnField!==null && presentation?.rowGrandTotals===false)for(const row of report)row.pop();
  return placePivot(ast,source,sheet,range,at,report,returned,editing);
}

function placePivot(ast: SpreadsheetSnapshot,source: PivotDataSource['source'],sheet: ToolSheet | undefined,range: XlsxCellRangeReference | undefined,at: XlsxCellReference,report: PivotValue[][],returned: PivotDraft,editing?: PivotEditing){
  const location=ref(at.row,at.column)+':'+ref(at.row+report.length-1,at.column+requirePivot(report[0]).length-1);
  const target=parseXlsxCellRangeReference(location);
  const blockers: string[]=[];
  if(sheet&&source.kind!=='external'&&source.id===sheet.id && range && overlap(range,target)) blockers.push('Pivot destination overlaps its source range');
  const tables=pivotContext(ast).catalog?.pivotTables.filter(item=>item.sourcePart===sheet?.partPath&&item.id!==editing?.table.id);
  for(const list of [sheet?.mergedRanges,sheet?.tables,tables]) {
    if(list?.some(item=>{
      const reference=pivotStructureReference(item);
      return reference && overlap(parseXlsxCellRangeReference(reference),target);
    })) blockers.push('Pivot destination overlaps a worksheet structure');
  }
  const prior=editing?.table.location && parseXlsxCellRangeReference(editing.table.location.reference);
  const insideOwnReport=(cell: XlsxCellReference)=>prior && cell.row>=prior.start.row && cell.row<=prior.end.row
    && cell.column>=prior.start.column && cell.column<=prior.end.column;
  const occupied=new Set(sheet?.cells.filter(cell=>(cell.content || cell.formula || cell.formulaMembership || cell.metadata)
    && !insideOwnReport(cell)).map(item=>item.reference));
  const rows=report.map((cells,i)=>({fields:cells.map((value,j): ReportCell & {value: ReturnType<typeof addressValue>}=>({
    cell:ref(at.row+i,at.column+j),value:addressValue(value),
    content:value.kind==='text'||value.kind==='date' ? {kind:'inlineString',value:{kind:'plain',text:value.value}} : value,
  }))}));
  const collisions=rows.flatMap(row=>row.fields.map(field=>field.cell).filter(cell=>occupied.has(cell)));
  if(!editing&&sheet?.protection?.sheet)assertPivotWrites(ast,sheet,rows.flatMap(row=>row.fields));
  return {sheet,rows,collisions,blockers,definition:{...returned,location},destination:location};
}

function nextPivotName(ast: SpreadsheetSnapshot,requested: string | undefined,query=false) {
  const existing=new Set((pivotContext(ast).catalog?.pivotTables ?? []).map(item=>item.name.toLocaleLowerCase('und')));
  if(requested!==undefined && requested!=='') {
    if(typeof requested!=='string' || !/^[\p{L}_][\p{L}\p{N}_.]{0,127}$/u.test(requested)
      || existing.has(requested.toLocaleLowerCase('und'))) throw new Error('Use an available pivot table name');
    return requested;
  }
  let part=1;
  const prefix=query?'数据透视表':'PivotTable';
  while(existing.has(prefix.toLocaleLowerCase('und')+part)) part+=1;
  return prefix+part;
}

function nextCacheId(ast: SpreadsheetSnapshot) {
  return Math.max(0,...(pivotContext(ast).book.pivotCaches ?? []).map(item=>item.cacheId),...(pivotContext(ast).catalog?.pivotCacheDefinitions ?? []).map(item=>item.cacheId ?? 0))+1;
}

// Recommendations are derived from the active table's typed AST values. Limit
// both card count and preview size, and never materialize a sheet on read.
function tableRecommendations(ast: SpreadsheetSnapshot,request: PivotRequest) {
  const source=captureXlsxPivotSource(ast,request);
  const {headers,records}=source;
  const fields=headers.map((title,index)=>{
    const body=records.map(row=>row[index]).filter(value=>value!==undefined).filter(value=>value.kind!=='blank');
    return {title,index,numeric:body.length>0&&body.every(value=>value.kind==='number'),
      distinct:new Set(body.map(key)).size,populated:body.length};
  }).filter(f=>f.populated);
  if(fields.length<2)throw Error('需要至少两列带有数据的字段。');
  type Field=typeof fields[number];
  const axisRank=(f: Field)=>(f.distinct>1&&f.distinct<records.length?0:f.distinct===1?2:4)+Number(f.numeric);
  const axes=[...fields].sort((a,b)=>axisRank(a)-axisRank(b)||a.index-b.index);
  const firstValue=fields.find(f=>f.numeric&&f.index!==requirePivot(axes[0]).index)??fields.find(f=>f.index!==requirePivot(axes[0]).index);
  const candidates:{rowField:number;valueField:number;columnField:number|null;subtotal:string}[]=[];
  function add(row: Field | undefined,measure: Field | undefined,column?: Field | null,subtotal='count') {
    if(!row||!measure||row.index===measure.index||column&&[row.index,measure.index].includes(column.index))return;
    const rowCount=row.distinct+Number(row.populated<records.length)+2+Number(!!column);
    const columnCount=column?column.distinct+Number(column.populated<records.length)+2:2;
    if(rowCount*columnCount>50_000||columnCount>MAX_XLSX_COLUMN)return;
    const spec={rowField:row.index,valueField:measure.index,columnField:column?.index??null,subtotal};
    if(candidates.some(v=>JSON.stringify(v)===JSON.stringify(spec)))return;
    candidates.push(spec);
  }
  add(axes[0],firstValue);
  for(const row of axes.slice(1,3)){
    // Pair ordinal groups with a measured quantity when available, text
    // groups with the first populated record identifier.
    const measure=row.numeric&&fields.find(f=>f.numeric&&f!==row);
    add(row,(measure||fields.find(f=>f!==row)));
  }
  const cross=fields.find(f=>!axes.slice(0,2).includes(f));
  if(axes.length>=3)add(axes[0],cross,axes[1]);
  for(const row of axes.slice(0,4)){
    const measure=fields.find(f=>f.numeric&&f!==row);
    add(row,measure,null,'sum');
    add(row,measure,null,'average');
    add(row,fields.find(f=>!f.numeric&&f!==row));
  }
  const cards: Array<typeof candidates[number] & {values:(string|number|boolean|null)[][];destination:string;columns:number;rowCount:number}>=[];
  for(const spec of candidates){
    if(cards.length>=8)break;
    const plan=calculatePivotPlan(ast,{...request,...spec,name:'',destination:'A3'},undefined,source);
    const rows=plan.rows.length>7?[...plan.rows.slice(0,6),requirePivot(plan.rows.at(-1))]:plan.rows;
    const values=rows.map(({fields})=>(fields.length>6?[...fields.slice(0,5),requirePivot(fields.at(-1))]:fields).map(f=>f.value));
    cards.push({...spec,values,destination:plan.destination,columns:requirePivot(plan.rows[0]).fields.length,
      rowCount:plan.rows.length});
  }
  if(!cards.length)throw Error('汇总结果超出预览范围，请自定义汇总字段。');
  return {headers,cards,table:source.tableName};
}

export function readXlsxPivotTool(ast: SpreadsheetSnapshot,request: PivotRequest) {
  if(request.view==='pivotSource'&&request.sourceTableId!==undefined)return tableRecommendations(ast,request);
  if(request.view==='pivotSource') {
    const input=dataToolContext(ast,{...optionalField('sheetId', request.sourceSheetId),...optionalField('range', request.range)});
    const {range,value,width,height}=input;
    if(width*height>50_000 || width<2 || height<2) throw new Error('Choose a pivot source with a header row and detail rows');
    return {fields:Array.from({length:width},(_,index)=>{
      const cell=ref(range.start.row,range.start.column+index);
      const header=value(cell);
      const numeric=Array.from({length:height-1},(_,offset)=>ref(range.start.row+offset+1,range.start.column+index))
        .some(cell=>value(cell).kind==='number');
      return {label:header.value ?? cell,index,numeric};
    })};
  }
  // The target sheet is allocated only when the batch is accepted.
  const newSheet=request.sourceTableId&&typeof request.sheetId==='string'&&request.sheetId.startsWith('@new:');
  const plan=calculatePivotPlan(ast,request,undefined,newSheet?captureXlsxPivotSource(ast,request):undefined);
  return {name:plan.definition.name,destination:plan.destination,blockers:plan.blockers,collisions:plan.collisions.slice(0,30),
    collisionCount:plan.collisions.length,rows:plan.rows.slice(0,100).map(row=>row.fields.map(({cell,value})=>({cell,value})))};
}

type StagedPivotSheet = {id:string;pivotTables?:readonly PivotTable[]};
type PivotHolder = {
  preview?:{workbook:{sheets:readonly StagedPivotSheet[]}};
  gridEdits?:readonly {kind:string}[];
};

export function stageXlsxPivotDefinition(ast:SpreadsheetSnapshot & PivotHolder,plan: {
  definition:PivotDraft & {location:string}; sheet:{partPath?:string}
}) {
  const preview=requirePivot(ast.preview);
  const gridEdits=requirePivot(ast.gridEdits);
  const edit:Omit<PivotDefinitionEdit,'kind'>=Object.freeze({...plan.definition,destinationPart:requirePivot(plan.sheet.partPath)});
  const {recordsPart,cachePart,tablePart}=xlsxPivotPartPaths(ast.workbook.partPath,edit.cacheId);
  const itemTags={blank:'m',text:'s',number:'n',boolean:'b',date:'d',error:'e'};
  const primitive=(value: PivotValue)=>value.kind==='error' ? value : addressValue(value);
  const catalog=requirePivot(pivotContext(ast).catalog);
  // Reserve relationships in the same order as the writer, including edits
  // staged earlier in this workbook but absent from the input package.
  const nextRelationship=(part:string,staged:readonly {relationshipId:string}[])=>{
    const ids=new Set(ast.source.relationships.filter(link=>link.source===part).map(link=>link.id));
    for(const item of staged)ids.add(item.relationshipId);
    let index=1;
    while(ids.has('rId'+index)) index++;
    return 'rId'+index;
  };
  const properties=(local:string,attributes:Record<string,string|number>)=>pivotAttributes(ooxmlElement(ooxmlName('',local,''),
    Object.entries(attributes).map(([name,value])=>({name:ooxmlName('',name,''),value:String(value)}))));
  const definition=Object.freeze<PivotCache>({
    id:`workbook:pivot-cache-definition:${edit.cacheId}`,
    relationshipId:nextRelationship(ast.workbook.partPath,catalog.pivotCacheDefinitions),
    execution:'blocked',refresh:'manual-authorization-required',fieldExtensions:Object.freeze([]),timelineData:false,
    properties:properties('pivotCacheDefinition',{recordCount:edit.records.length,createdVersion:3,refreshedVersion:3,minRefreshableVersion:3}),cacheId:edit.cacheId,partPath:cachePart,
    source:Object.freeze(edit.queryConnectionId!==undefined?{kind:'external',connectionId:edit.queryConnectionId}:
      edit.sourceTableName?{kind:'worksheet',definedName:edit.sourceTableName}:
      {kind:'worksheet',...optionalField('sheetName', edit.sourceSheet),...optionalField('reference', edit.sourceRange)}),
    recordCount:edit.records.length,saveData:true,refreshOnLoad:false,calculatedItems:Object.freeze([]),
    fields:Object.freeze(edit.headers.map((name: string,index: number)=>Object.freeze({index,name,databaseField:true,
      properties:properties('cacheField',{name,numFmtId:0}),
      sharedItems:Object.freeze(requirePivot(edit.shared[index]).map(primitive)),
      sharedItemTypes:Object.freeze(requirePivot(edit.shared[index]).map(v=>itemTags[v.kind]))}))),
    records:Object.freeze({partPath:recordsPart,count:edit.records.length,rows:Object.freeze(edit.records.map(row=>Object.freeze(row.map(primitive))))}),
  });
  const axes = (index: number|null) => {
    const item = (kind: string, indexes: number[]) => Object.freeze({ kind, indexes: Object.freeze(indexes), dataField: 0, repeat: 0 });
    return Object.freeze({
      fields: Object.freeze(index === null ? [] : [index]),
      items: Object.freeze(index === null ? [item('data', [0])]
        : [...requirePivot(edit.shared[index]).map((_, at: number) => item('data', [at])), item('grand', [0])]),
    });
  };
  const table=Object.freeze<PivotTable>({
    id:`worksheet:pivot-table:${encodeURIComponent(tablePart)}`,
    relationshipId:nextRelationship(edit.destinationPart,catalog.pivotTables.filter(t=>t.sourcePart===edit.destinationPart)),
    execution:'blocked',chartFormats:Object.freeze([]),
    properties:properties('pivotTableDefinition',{name:edit.name,cacheId:edit.cacheId,dataCaption:edit.dataCaption,
      compact:0,compactData:0,outline:Number(edit.queryConnectionId!==undefined),outlineData:Number(edit.queryConnectionId!==undefined)}),sourcePart:edit.destinationPart,partPath:tablePart,name:edit.name,
    cacheId:edit.cacheId,cachePartPath:cachePart,dataCaption:edit.dataCaption,refreshDataOnOpen:false,
    layout:Object.freeze(edit.queryConnectionId!==undefined
      ?{mode:'outline',compact:false,outline:true,compactData:false,outlineData:true,indent:0}
      :{mode:'tabular',compact:false,outline:false,compactData:false,outlineData:false,indent:1}),
    location:Object.freeze({reference:edit.location,firstHeaderRow:Number(edit.queryConnectionId!==undefined||edit.columnField!==null),
      firstDataRow:edit.columnField===null||edit.rowField===null?1:2,firstDataColumn:Number(edit.rowField!==null),rowPageCount:0,columnPageCount:0}),
    fields:Object.freeze(edit.headers.map((_,index)=>{
      const axis=index===edit.rowField?'axisRow':index===edit.columnField?'axisCol':undefined;
      return Object.freeze({index,...optionalField('axis', axis),subtotalTop:true,repeatLabels:false,insertBlankRow:false,insertPageBreak:false,
      properties:properties('pivotField',{compact:0,showAll:0,...(axis?{axis,defaultSubtotal:0}:{}),...(index===edit.valueField?{dataField:1}:{})}),
      dataField:index===edit.valueField,showAll:false, compact:false, outline:true, defaultSubtotal:false, subtotals:Object.freeze([]),
      items:Object.freeze(requirePivot(edit.shared[index]).map((_,at: number)=>Object.freeze({cacheIndex:at,kind:'data',hidden:false})))})})),
    dataFields:Object.freeze(edit.valueField===null?[]:[Object.freeze({name:edit.fieldCaption,field:edit.valueField,subtotal:edit.subtotal,
      showDataAs:'normal',baseField:-1,baseItem:1048832,numberFormatId:0})]),
    dataOnRows:false, rowAxis:axes(edit.rowField), columnAxis:axes(edit.columnField), pageFields:Object.freeze([]),
    rowGrandTotals:true,columnGrandTotals:true,showDrill:true,showHeaders:true,
  });
  const advancedData:PivotCatalog=Object.freeze({...catalog,
    pivotCacheDefinitions:Object.freeze([...catalog.pivotCacheDefinitions,definition]),
    pivotTables:Object.freeze([...catalog.pivotTables,table]),cachedValuesMayBeStale:true,
  });
  const sheets=preview.workbook.sheets.map(sheet=>sheet.id===edit.sheetId ? Object.freeze({
    ...sheet,pivotTables:Object.freeze([...(sheet.pivotTables ?? []),table]),
  }) : sheet);
  return {table,ast:Object.freeze({...ast,workbook:Object.freeze({...ast.workbook,advancedData}),
    preview:Object.freeze({...preview,workbook:Object.freeze({...preview.workbook,advancedData,sheets:Object.freeze(sheets)})}),
    gridEdits:Object.freeze([...gridEdits,Object.freeze({kind:'sheet.addPivotDefinition',...edit})]),
    dirtyNodeIds:Object.freeze([...new Set([...ast.dirtyNodeIds,table.id,definition.id])]),
  })};
}
