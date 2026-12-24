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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import type { PivotValue, ReportCell } from '../spreadsheet/gridEdits.js';
import type { PivotTable, PivotCache } from '../spreadsheet/advancedData.js';
import type { PivotRequest, PivotPresentation, PivotRevision, PivotGroupSettings, PivotSelectors, PivotDataSource } from '../spreadsheet/pivotPlans.js';
import type { CellContent } from '../spreadsheet/calculationTypes.js';
import { pivotContext, requirePivot, pivotStructureReference } from '../spreadsheet/pivotPlans.js';
import type { SpreadsheetSnapshot } from '../spreadsheet/spreadsheetTypes.js';
import type { XlsxCellRangeReference } from '@mokrew/document/opc/ooxml/index';
import { effectivePivotSource } from './pivotSourceRange.js';
import { localSourceKind } from '../spreadsheet/localQuery.js';
import { createHash } from 'node:crypto';
import { cacheBlocked, unsupportedRefresh } from '../spreadsheet/pivotVersionSettings.js';
import { isPivotAggregation } from '../spreadsheet/pivotCalculationSettings.js';
import { timelineSourceKey, timelineInstant, timelineDay } from '../spreadsheet/timelineDate.js';
import { planMemberGroup } from './pivotMemberGroups.js';
import { assertPivotWrites, pivotLocked } from './protectionView.js';
import { canRebuildPivotRows } from '../spreadsheet/pivotGroupEditor.js';
import { xlsxCalendarSystem } from '../spreadsheet/dateSerial.js';
import { linkedRefresh,refreshSelections } from './pivotRefreshLinks.js';
import { captureXlsxPivotSource, planNativeXlsxPivot, pivotMembers, pivotKey, pivotRelativeBase } from './pivotTool.js';
import { findPivotDateFields, planPivotDateGrouping, pivotDateUnits, pivotDateValue } from './pivotDates.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';

const displays=new Set(['normal','percentOfTotal','percentOfRow','percentOfCol','difference','percent','percentDiff','runTotal','index']);
const totalOptions=['auto','none','sum','countA','avg','max','min','product','count','stdDev','stdDevP','var','varP'];
type LinkedRefresh=NonNullable<ReturnType<typeof linkedRefresh>>;
type FilterScope={cachePart:string;pivots:Set<string>;field:number;axisSelections:Map<number,Set<number>>;
  controls?:readonly {partPath:string}[];controlPart?:string;refresh?:false;includes?:(row:PivotValue[])=>boolean};
type Scope=FilterScope | LinkedRefresh;
type CacheItem=PivotCache['fields'][number]['sharedItems'][number];
const ignored=(field:PivotTable['fields'][number]|undefined)=>field&&'ignored' in field&&field.ignored;
const hasContent=(content:CellContent|undefined)=>content!==undefined&&content.kind!=='blank';

export function reportSettings(table: PivotTable):PivotPresentation {
  const row=requirePivot(table.fields[requirePivot(table.rowAxis.fields[0])]);
  const measure=requirePivot(table.dataFields[0]),page=table.pageFields[0];
  const columnIndex=table.columnAxis.fields[0];
  const column=columnIndex===undefined?undefined:table.fields[columnIndex];
  // Native data/page fields point into the report's items, while the editing
  // surface addresses members of the common cache (MS-OI29500 §2.1.752, §2.1.779).
  const member=(field: number,index: number)=>table.fields[field]?.items[index]?.cacheIndex??index;
  return omitUndefined({rowGrandTotals:table.rowGrandTotals,columnGrandTotals:table.columnGrandTotals,
    rowSort:row.sortType??'manual',columnSort:column?.sortType??'manual',
    showDrill:table.showDrill,showHeaders:table.showHeaders,repeatLabels:row.repeatLabels===true,layout:table.layout?.mode??'tabular',style:table.style,caption:row.name??'',
    summary:row.defaultSubtotal?'auto':row.subtotals[0]??'none',summaryTop:row.subtotalTop,
    showAll:row.showAll,insertBlankRow:row.insertBlankRow,insertPageBreak:row.insertPageBreak,
    showDataAs:measure.showDataAs,baseField:measure.baseField,baseItem:member(measure.baseField,measure.baseItem),numberFormatId:measure.numberFormatId??0,
    filter:page?.field??null,selected:page?.field===undefined||page.selected===undefined?null:member(page.field,page.selected)});
}
function validateSettings(edit: PivotPresentation,fields: PivotCache['fields'],selectors: PivotSelectors,original: PivotPresentation) {
  const {style,filter,caption,layout,showDataAs,numberFormatId,summary}=edit;
  if (!['compact','outline','tabular'].includes(layout)||!displays.has(showDataAs)||!totalOptions.includes(summary)||
    typeof caption!=='string'||caption.length>255||!Number.isInteger(numberFormatId)||numberFormatId<0||numberFormatId>65535||
    style?.name && !/^PivotStyle(?:Light|Medium|Dark)[1-9]\d?$/u.test(style.name) && style.name!==original.style?.name)
    throw new Error('请检查透视表布局、标题、显示方式或格式。');
  if([edit.rowSort,edit.columnSort].some(sort=>!['manual','ascending','descending'].includes(sort)))
    throw new Error('请选择有效的透视表排序方式。');
  if(filter!==null&&(!Number.isInteger(filter)||!fields[filter]||[selectors.rowField,selectors.columnField,selectors.valueField].includes(filter)))
    throw new Error('报表筛选字段不能和行、列或值字段重复。');
  if (['difference','percent','percentDiff','runTotal'].includes(showDataAs)&&
    (!Number.isInteger(edit.baseField)||![selectors.rowField,selectors.columnField].includes(edit.baseField)))
    throw new Error('请选择当前行或列中的基准字段。');
}
const totals=new Set(['sum','average','count','countNums','max','min']);
function scalar(value: CacheItem | undefined):PivotValue {
  if(value==null)return {kind:'blank'};
  if(typeof value==='number')return {kind:'number',value};
  if(typeof value==='boolean')return {kind:'boolean',value};
  if(typeof value==='string')return {kind:'text',value};
  if(value.kind==='error')return value;
  throw new Error('Unresolved PivotTable shared item.');
}
function member(value:CacheItem,format?:string):PivotValue {
  return format==='d'&&typeof value==='string'?{kind:'date',value}:scalar(value);
}
const display=(value:PivotValue|undefined)=>!value||value.kind==='blank'?'(空白)':String(value.kind==='error'?value.code:value.value);
const bounds=(reference: string)=>parseXlsxCellRangeReference(reference);
const intersect=(a: Pick<XlsxCellRangeReference,'start'|'end'>,b: XlsxCellRangeReference)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;

function findReport(ast: SpreadsheetSnapshot,request: PivotRequest) {
  const {sheets,catalog}=pivotContext(ast);
  const sheet=request.sheetId===undefined?undefined:sheets.get(request.sheetId);
  if(!sheet||sheet.opaqueSource) return {error:'Pivot worksheet is not available'};
  const position=typeof request.cell==='string'?parseXlsxCellReference(request.cell):undefined;
  const table=catalog?.pivotTables.find(item=>{
    if(item.sourcePart!==sheet.partPath) return false;
    if(request.pivotId!==undefined) return item.id===request.pivotId;
    const area=position&&item.location&&bounds(item.location.reference);
    if(area&&item.pageFields.length===1&&position.row===area.start.row-2&&position.column>=area.start.column&&
       position.column<=area.start.column+1&&catalog.pivotCacheDefinitions.some(c=>c.cacheId===item.cacheId&&c.source.kind==='external'))return true;
    return area && position.row>=area.start.row && position.row<=area.end.row
      && position.column>=area.start.column&&position.column<=area.end.column;
  });
  if(!catalog||!table) return {error:'Select a PivotTable on the current worksheet'};
  const cache=catalog.pivotCacheDefinitions.find(item=>item.cacheId===table.cacheId&&(!table.cachePartPath||table.cachePartPath===item.partPath));
  return {table,cache,catalog,sheet};
}

function locate(ast: SpreadsheetSnapshot,request: PivotRequest,scope?: Scope) {
  const report=findReport(ast,request);
  if(report.error!==undefined) return {error:report.error};
  const {table,catalog}=report;
  let {cache}=report;
  if(cache?.dynamicSource||cache?.source.definedName){
    const binding=effectivePivotSource(ast,cache);
    if(!binding)return {error:'无法将透视缓存扩展来源解析为本地工作表区域。'};
    cache={...cache,source:binding};
  }
  if(cache&&cacheBlocked(cache)&&(!scope||scope.refresh))return {error:'透视缓存要求未支持的刷新功能。'};
  const {sheets}=pivotContext(ast);
  const source=cache&&[...sheets.values()].find(item=>item.name===cache.source.sheetName&&!item.opaqueSource);
  if(!cache||!source||source.opaqueSource||cache.source.kind!=='worksheet'||!cache.source.reference||!cache.records
      ||cache.calculatedItems.length||(!scope&&cache.extensionCacheId!==undefined)
      ||scope&&scope.cachePart!==cache.partPath
      ||cache.fields.some(field=>field.formula||!field.databaseField))
    return {error:'This pivot cache needs an unsupported connection or calculated field'};
  const grouped=cache.fields.filter(field=>field.group);
  const first=grouped[0];
  if(scope&&first||grouped.length>1||first?.group&&(first.group.base!==first.index||first.group.parent!==undefined
      ||!pivotDateUnits.has(first.group.range?.kind??'')&&first.group.range?.kind!=='range'&&!first.group.members.length))
    return {error:'This pivot cache uses an unsupported native grouping layout'};
  let grouping:PivotGroupSettings|null=null;
  if(first?.group){
    const g=first.group;
    if(g.members.length){
      const index=g.members.find(i=>g.members.indexOf(i)!==g.members.lastIndexOf(i));
      if(index===undefined)return {error:'无法识别离散分组成员。'};
      grouping={field:first.index,unit:'selection',name:String(g.items[index]),members:first.sharedItems.filter((_,i)=>g.members[i]===index).map(String)};
    }else if(g.range) grouping={field:first.index,unit:g.range.kind,...(g.range.kind==='range'?omitUndefined({start:g.range.start,end:g.range.end,interval:g.range.interval}):{})};
  }
  const dateFields=findPivotDateFields(source,bounds(cache.source.reference),cache.fields);
  const related=catalog.pivotTables.filter(item=>item.cacheId===cache.cacheId&&(!item.cachePartPath||item.cachePartPath===cache.partPath)
    &&(!scope||scope.pivots.has(item.id)));
  const reports: Array<{table:PivotTable;destination:import('../spreadsheet/spreadsheetTypes.js').ToolSheet;measure:PivotTable['dataFields'][number];location:NonNullable<PivotTable['location']>}>=[];
  for(const view of related){
    const destination=[...sheets.values()].find(item=>item.partPath===view.sourcePart&&!item.opaqueSource);
    const measure=view.dataFields[0];
    const authorship=catalog?.pivotLinks;
    const chart=authorship?.charts.some(link=>link.worksheetPivot&&link.name?.toLowerCase()===view.name.toLowerCase());
    const interactive=[...(authorship?.slicers??[]),...(authorship?.timelines??[])]
      .some(link=>link.partPath!==(scope?.refresh?undefined:scope?.controlPart)&&!scope?.controls?.some(c=>c.partPath===link.partPath)&&link.references.some(reference=>reference.name.toLowerCase()===view.name.toLowerCase()));
    if(view.subtotalExtensions?.some(e=>e.element!=='pivotAreaReferenceSubtotals'&&e.subtotals.length))
      return {error:'当前透视表需要保留扩展小计的位置，不能重建字段。'};
    if(unsupportedRefresh(view))return {error:'当前透视表包含需要保留的版本或筛选设置，无法重建。'};
    if(pivotLocked(destination?.protection))return {error:'工作表受保护，无法修改关联数据透视表。',code:'XLSX_PROTECTED'};
    if(!destination||destination.opaqueSource||!measure||!view.location||view.rowAxis.fields.length!==1||view.columnAxis.fields.length>1
        ||view.pageFields.length>1||view.dataFields.length!==1||(!totals.has(measure?.subtotal)&&!isPivotAggregation(measure.aggregationType??''))||!displays.has(measure.showDataAs)
        ||[...view.rowAxis.fields,...view.columnAxis.fields,...view.pageFields.map(f=>f.field),measure.field].some(i=>i===undefined||ignored(view.fields[i]))
        ||scope&&!scope.refresh&&![...view.rowAxis.fields,...view.columnAxis.fields].includes(scope.field)
        ||view.fields.some(field=>field.items.some(item=>item.detailsHidden||item.hidden&&(scope?.refresh||field.index!==scope?.field)
          &&(scope?.refresh||!scope?.axisSelections.has(field.index))
          &&(scope&&!scope.refresh||cache.fields[field.index]?.group||![...view.rowAxis.fields,...view.columnAxis.fields].includes(field.index))))
        ||view.chartFormats?.length||chart||interactive) return {error:'This workbook has a linked or advanced PivotTable layout'};
    reports.push({table:view,destination,measure,location:view.location});
  }
  if(!reports.length||scope&&reports.length!==scope.pivots.size) return {error:'The control references unavailable PivotTables'};
  return {table,cache,source,reports,dateFields,grouping,reference:cache.source.reference,records:cache.records,catalog};
}

// Locally imported query reports have no worksheet source. Only rearrange
// their native cached values. Never use a connection path to fetch new data.
function queryReport(ast: SpreadsheetSnapshot,request: PivotRequest){
  const found=findReport(ast,request);
  if (found.error!==undefined) return;
  const {table,cache,catalog}=found;
  if(cache?.source.kind!=='external'||!cache.records||cache.source.connectionId===undefined)return;
  const sources=pivotContext(ast).book.connections?.filter(c=>c.connectionId===cache.source.connectionId&&!c.deleted);
  const connection=sources?.[0];
  if(!connection||sources?.length!==1||!localSourceKind(connection.localSpec)||connection.refreshOnLoad||
    cache.invalid||!cache.saveData||cache.refreshOnLoad||cacheBlocked(cache))return;
  const fields=cache.fields,rows=cache.records.rows;
  const page=table.pageFields[0],filter=page?.field??null;
  if(!table.location||table.fields.length!==fields.length||fields.length<2||!rows.length||
     rows.length!==cache.records.count||rows.length!==cache.recordCount||
     (rows.length+1)*fields.length>50000||rows.some(row=>row.length!==fields.length)||
     fields.some(f=>f.group||f.formula||!f.databaseField)||cache.calculatedItems.length||
     catalog.pivotTables.filter(t=>t.cacheId===cache.cacheId).length!==1||
     table.rowAxis.fields.length>1||table.columnAxis.fields.length>1||table.pageFields.length>1||
     table.dataFields.length>1||table.dataFields[0]?.aggregationType||cache.extensionCacheId!==undefined||
     table.fields.some(f=>f.items.some(i=>i.detailsHidden||i.hidden&&f.index!==filter&&
       (f.axis||!f.properties?.multipleItemSelectionAllowed||table.dataFields.some(m=>m.field===f.index)))))return;
  let selected:number[]|null=null;
  if(page){
    if(filter===null||!fields[filter]||bounds(table.location.reference).start.row<3||
       [...table.rowAxis.fields,...table.columnAxis.fields,table.dataFields[0]?.field].includes(filter))return;
    const items=table.fields[filter]?.items;
    if(!items)return;
    if(page.selected!=null){const index=items[page.selected]?.cacheIndex;if(index===undefined)return;selected=[index];}
    else if(items.some(i=>i.hidden))selected=items.filter(i=>!i.hidden&&i.cacheIndex!=null).flatMap(i=>i.cacheIndex===undefined?[]:[i.cacheIndex]);
    if(selected&&(!selected.length||selected.some(i=>!Number.isInteger(i)||i<0||i>=requirePivot(fields[filter]).sharedItems.length)))return;
  }
  // Bind the picker to this exact report and the cache the user inspected.
  // A stale field index must not target a replacement source or layout.
  const digest=createHash('sha256').update(JSON.stringify([table.id,table.location.reference,table.cacheId,
    table.rowAxis.fields,table.columnAxis.fields,table.dataFields,filter,selected,cache.source.connectionId,
    connection.localSpec,fields.map(f=>[f.name,f.sharedItems,f.sharedItemTypes]),rows])).digest('hex');
  return {table,cache,fields,rows,digest,filter,selected,location:table.location,connectionId:cache.source.connectionId,catalog};
}

function reviseQueryReport(ast: SpreadsheetSnapshot,command: PivotRequest):PivotRevision{
  const info=queryReport(ast,command);
  if(!info||command.kind!=='sheet.revisePivotFields'||command.pivotId!==info.table.id)
    throw Error('请重新选择本地查询透视表。');
  const {table,cache,fields,rows}=info;
  if(command.queryFields?.digest!==info.digest)throw Error('查询缓存或布局已变化，请重新选择透视表。');
  const {row,column,value,subtotal,filter=null,selected=null}=command.queryFields??{};
  if([row,column,value,filter].some(i=>i!==null&&(!Number.isInteger(i)||!fields[i]))||!totals.has(subtotal)||
    filter!==null&&[row,column,value].includes(filter))
    throw Error('请选择有效的本地透视表字段。');
  if(selected!==null&&(!isList(selected)||!selected.length||filter===null||
    selected.some(i=>!Number.isInteger(i)||i<0||i>=requirePivot(fields[filter]).sharedItems.length)||new Set(selected).size!==selected.length))
    throw Error('请选择有效的报表筛选项。');
  const previous=bounds(info.location.reference);
  // A page field occupies two cells above the report, with a one-row gap.
  // External shifts the body only when it starts too high; removing a page field
  // clears its cells but does not pull other cells back up through the gap.
  const origin={...previous.start,row:Math.max(1,previous.start.row-2)};
  const pageCells=filter===null&&info.filter===null?[]:
    [0,1].map(delta=>formatXlsxCellReference({...origin,column:origin.column+delta}));
  const ownedPage=new Set(info.filter!==null?pageCells:[]);
  const data:PivotDataSource={source:{kind:'external',connectionId:info.connectionId},headers:fields.map(f=>f.name),records:rows.map(r=>r.map(scalar))};
  const target={...optionalField('sheetId', command.sheetId),destination:formatXlsxCellReference(filter===null?previous.start:{...origin,row:origin.row+2}),
    rowField:row,columnField:column,valueField:value,subtotal};
  const shared=fields.map(f=>f.sharedItems.map(scalar));
  const keys=shared.map(items=>new Map(items.map((v,i)=>[pivotKey(v),i])));
  const scope={axisSelections:new Map<number,Set<number>>(),cacheSize:(field:number)=>requirePivot(shared[field]).length,cacheIndex:(field:number,v:PivotValue)=>{
    const index=keys[field]?.get(pivotKey(v));
    if(index===undefined)throw Error('透视缓存与字段不一致。');
    return index;
  }};
  const selection=selected&&new Set(selected);
  if(selection&&filter!==null){
    data.records=data.records.filter(r=>selection.has(scope.cacheIndex(filter,requirePivot(r[filter]))));
    if(!data.records.length)throw Error('报表筛选项没有匹配的记录。');
  }
  const report=planNativeXlsxPivot(ast,target,{table,data,shared,scope});
  if(report.blockers.length)throw Error(report.blockers.join(' · '));
  if(report.collisions.length)throw Error('目标区域已有数据，请先腾出 '+report.collisions[0]);
  const sheet=report.sheet;
  const writes:ReportCell[]=report.rows.flatMap(r=>r.fields.map(({cell,content})=>({cell,content})));
  if(filter!==null){
    const area={start:origin,end:{...origin,column:origin.column+1}};
    for(const structure of [...sheet.mergedRanges??[],...sheet.tables??[],
      ...info.catalog.pivotTables.filter(t=>t.id!==table.id&&t.sourcePart===sheet.partPath)]){
      const ref=pivotStructureReference(structure);
      if(ref&&intersect(area,bounds(ref)))throw Error('报表筛选区与其他工作表结构重叠。');
    }
    const filterField=requirePivot(fields[filter]);
    const all=filterField.sharedItems;
    const members=all.map((_,i)=>i).sort((a,b)=>String(all[a]).localeCompare(String(all[b]),undefined,{numeric:true}));
    const visible=members.filter(i=>!selection||selection.has(i));
    const hidden=members.filter(i=>selection&&!selection.has(i));
    report.definition.queryPage={filter,members,hidden:new Set(hidden)};
    const label=!hidden.length?'(全部)':visible.length===1?String(all[requirePivot(visible[0])]??'(空白)'):'(多项)';
    for(const [index,text] of [filterField.name,label].entries())
      writes.push({cell:requirePivot(pageCells[index]),content:{kind:'inlineString',value:{kind:'plain',text}}});
  }else report.definition.queryPage={filter:null};
  const occupied=new Set(writes.map(w=>w.cell));
  for(const cell of ownedPage)if(!occupied.has(cell))writes.push({cell,content:{kind:'blank'}});
  for(let r=previous.start.row;r<=previous.end.row;r++)for(let c=previous.start.column;c<=previous.end.column;c++){
    const cell=formatXlsxCellReference({row:r,column:c});
    if(!occupied.has(cell))writes.push({cell,content:{kind:'blank'}});
    if(writes.length>100000)throw Error('原透视表区域过大。');
  }
  const empty=!table.rowAxis.fields.length&&!table.columnAxis.fields.length&&!table.dataFields.length;
  for(const cell of sheet.cells){
    const inside=cell.row>=previous.start.row&&cell.row<=previous.end.row&&cell.column>=previous.start.column&&cell.column<=previous.end.column;
    if(!inside&&!ownedPage.has(cell.reference)&&!(filter!==null&&pageCells.includes(cell.reference)))continue;
    if(cell.formula||cell.formulaMembership||cell.metadata||!ownedPage.has(cell.reference)&&(!inside||empty)&&hasContent(cell.content))
      throw Error('原透视表区域含有其他数据，请先检查。');
  }
  assertPivotWrites(ast,sheet,writes);
  return {cache,preserveCache:true,queryRows:report.rows.map(r=>r.fields.map(f=>f.value)),
    plans:[{...report.definition,table,writes,writePresentation:true}]};
}

export function readXlsxPivotRevision(ast: SpreadsheetSnapshot,request: PivotRequest) {
  const query=queryReport(ast,request);
  if(query){
    const {table,cache,fields,rows}=query;
    const {start,end}=bounds(query.location.reference);
    const range=query.filter===null?query.location.reference:formatXlsxCellReference({...start,row:start.row-2})+':'+
      formatXlsxCellReference({...end,column:Math.max(end.column,start.column+1)});
    return {query:true,id:table.id,name:table.name,range,cacheId:cache.cacheId,digest:query.digest,
      filter:query.filter,selected:query.selected,filterItems:query.filter===null?[]:fields[query.filter]?.sharedItems.map(v=>String(v??'(空白)'))??[],
      fields:fields.map(({index,name})=>({index,name,numeric:rows.some(r=>typeof r[index]==='number')})),
      rows:table.rowAxis.fields[0]??null,columns:table.columnAxis.fields[0]??null,
      values:table.dataFields[0]?.field??null,subtotal:table.dataFields[0]?.subtotal??'sum',records:rows.length};
  }
  const info=locate(ast,request);
  if(info.error!==undefined) return {error:info.error};
  const {table,cache,reports,dateFields,grouping,records}=info;
  const measure=requirePivot(table.dataFields[0]);
  return {id:table.id,name:table.name,range:requirePivot(table.location).reference,cacheId:cache.cacheId,cachePart:cache.partPath,
    presentation:reportSettings(table),
    fields:cache.fields.map(({index,name,sharedItems})=>{
      const items=sharedItems.length?sharedItems.map(scalar):pivotMembers(records.rows.map(row=>[scalar(row[index])]),0);
      return {index,name,items:items.map(display)};
    }),rows:table.rowAxis.fields[0],columns:table.columnAxis.fields[0]??null,
    values:measure.field,subtotal:measure.subtotal,records:records.count,dependentReports:reports.map(report=>report.table.name),
    dateFields,grouping};
}

function fieldFilterContext(ast: SpreadsheetSnapshot,request: PivotRequest) {
  const report=findReport(ast,request);
  if(report.error!==undefined) return {error:report.error};
  const {table,cache}=report;
  if(!cache) return {error:'This PivotTable cache is unavailable'};
  const axes=[...table.rowAxis.fields,...table.columnAxis.fields].filter((index):index is number=>index!==undefined&&index>=0);
  const chart=report.catalog.pivotLinks?.charts.some(link=>link.worksheetPivot && link.name.toLowerCase()===table.name.toLowerCase());
  const hierarchy=(chart || table.rowAxis.fields.length>1 || table.rowAxis.fields.some(index=>index!==undefined&&cache.fields[index]?.group))
    && canRebuildPivotRows(table,cache);
  const candidates=axes.map(index=>{
    const field=cache.fields[index];
    return hierarchy && field?.group ? {...field,sharedItems:field.group.items} : field;
  });
  const fields=candidates.filter(field=>field!==undefined);
  const first=fields[0];
  if(!first||fields.length!==axes.length||fields.some(field=>!field.sharedItems.length))
    return {error:'This PivotTable has no available filter members'};
  const axisSelections=new Map(fields.map(field=>{
    const hidden=new Set(table.fields[field.index]?.items.filter(item=>item.hidden).map(item=>item.cacheIndex));
    return [field.index,new Set(Array.from(field.sharedItems.keys()).filter(index=>!hidden.has(index)))];
  }));
  const controls=(report.catalog.pivotLinks?.slicers??[]).filter(link=>link.kind==='tabular'
    &&link.extensionCacheId===cache.extensionCacheId&&link.references.some(ref=>ref.name.toLowerCase()===table.name.toLowerCase()));
  if(!hierarchy){
    for(const control of controls){
      const field=cache.fields.find(f=>f.name.toLowerCase()===control.field.toLowerCase());
      if(!field||axisSelections.has(field.index))continue;
      fields.push(field);
      axisSelections.set(field.index,new Set(control.items.filter(i=>i.selected).map(i=>i.index)));
    }
  }
  const timeline=fields.length!==1?undefined:report.catalog.pivotLinks?.timelines.find(link=>
    link.singleRange && link.bounds && link.views.length && link.field===first.name
      && report.catalog.pivotCacheDefinitions.some(entry=>entry.timelineData&&entry.extensionCacheId===link.extensionCacheId
          &&timelineSourceKey(cache.source)===timelineSourceKey(entry.source))
      && link.references.some(ref=>ref.name.toLowerCase()===table.name.toLowerCase()
          &&ref.sheetId===ast.workbook.sheets.find(s=>s.partPath===table.sourcePart)?.sheetId));
  if(timeline?.selection) {
    const {start,end}=timeline.selection;
    axisSelections.set(first.index,new Set(first.sharedItems.flatMap((item,index)=>{
      const date=timelineInstant(String(item));
      return date>=timelineInstant(start) && date<=timelineInstant(end) ? [index] : [];
    })));
  }
  const scope=omitUndefined({cachePart:cache.partPath,pivots:new Set([table.id]),field:first.index,axisSelections,hierarchy,controls,timeline,
    controlPart:timeline?.partPath??controls[0]?.partPath});
  if (pivotLocked(report.sheet.protection)) return {error:'This PivotTable is protected',code:'XLSX_PROTECTED'};
  if(!hierarchy){const checked=locate(ast,request,scope);if(checked.error!==undefined)return {error:checked.error,code:checked.code};}
  return {table,fields,scope};
}

export function readXlsxPivotFieldFilter(ast: SpreadsheetSnapshot,request: PivotRequest) {
  const context=fieldFilterContext(ast,request);
  if(context.error!==undefined) return {error:context.error};
  const {table,fields,scope}=context;
  return {id:table.id,name:table.name,fields:fields.map(field=>({
    index:field.index,name:table.fields[field.index]?.name??field.name,contiguousDates:Boolean(scope.timeline),
    items:field.sharedItems.map((item,index)=>({index,selected:requirePivot(scope.axisSelections.get(field.index)).has(index),
      label:item==null?null:typeof item==='object'&&item.kind==='error'?item.code:String(item)})),
  }))};
}

export function planXlsxPivotFieldFilter(ast: SpreadsheetSnapshot,command: PivotRequest) {
  const context=fieldFilterContext(ast,command);
  if(context.error!==undefined) throw Object.assign(new Error(context.error),{code:'code' in context?context.code:undefined});
  const {fields,scope}=context;
  if(!isList(command.filters)||!command.filters.length||command.filters.length>fields.length)
    throw new Error('Select a PivotTable field to filter');
  const seen=new Set<number>();
  let changed=false;
  for(const selection of command.filters){
    const {field:index,items}=selection??{};
    const field=fields.find(item=>item.index===index);
    const previous=scope.axisSelections.get(index);
    const next=isList(items) ? new Set<number>(items) : new Set<number>();
    if(!field||!previous||seen.has(index)||!next.size||next.size!==items.length
        ||[...next].some(id=>!Number.isInteger(id)||id<0||id>=field.sharedItems.length))
      throw new Error('Select at least one available PivotTable field member');
    seen.add(index);
    if(next.size!==previous.size||[...next].some(id=>!previous.has(id))) changed=true;
    scope.axisSelections.set(index,next);
  }
  if (!changed && !command.controlPart) return;
  if (scope.timeline) {
    const control=scope.timeline,view=requirePivot(control.views[0]),field=requirePivot(fields[0]);
    const selected=requirePivot(scope.axisSelections.get(field.index));
    const days=field.sharedItems.map((item,i)=>field.sharedItemTypes?.[i]==='d'?timelineDay(String(item)):'');
    const chosen=days.filter((_,index)=>selected.has(index)).sort();
    const start=requirePivot(chosen[0]),end=requirePivot(chosen.at(-1));
    if(days.some((day,index)=>!selected.has(index)&&day>=start&&day<=end))
      throw new Error('请选择连续的时间线日期范围。');
    return {timeline:{...optionalField('sheetId', ast.workbook.sheets.find(sheet=>sheet.partPath===view.sheetPart)?.id),
      cachePart:control.partPath,name:view.name,start,end}};
  }
  const controls=scope.controls.filter(control=>fields.some(field=>seen.has(field.index)
    &&field.name.toLowerCase()===control.field.toLowerCase()));
  return {table:context.table,scope,fields,controls,
    plan:scope.hierarchy ? undefined : planXlsxPivotRevision(ast,command,scope)};
}

export function planXlsxPivotRevision(ast: SpreadsheetSnapshot,command: PivotRequest,scope?: Scope):PivotRevision {
  if(command.queryFields!==undefined)return reviseQueryReport(ast,command);
  if(!scope&&command.kind==='sheet.refreshPivotCache'){
    const source=findReport(ast,command);
    if(source.error===undefined)scope=linkedRefresh(source.cache,source.catalog,ast.workbook.sheets);
    if(scope&&command.isolate)throw new Error('请先断开切片器或时间线，再单独调整数据源。');
  }
  const context=locate(ast,command,scope);
  if(context.error!==undefined) throw Object.assign(new Error(context.error),{code:'code' in context?context.code:undefined});
  const {table,cache,source,reports,dateFields,grouping:currentGroup,catalog}=context;
  const refresh=command.kind==='sheet.refreshPivotCache';
  // A cache rebuild would leave the associated rich records at their old
  // row indexes. A filter that reuses the cache may still be changed.
  if ((!scope || scope.refresh) && pivotContext(ast).book.extensions?.pivotRich?.items.some(
    info=>info.partPath===cache.partPath && info.recordsId!==undefined))
    throw new Error('该透视缓存含独立的富值记录，无法在保留对应关系的同时重建缓存。');
  const fromCache=(): PivotDataSource => ({
    source, range:bounds(context.reference), headers:cache.fields.map(field=>field.name),
    records:context.records.rows.map(row=>row.map((value,index)=>{
      const field=requirePivot(cache.fields[index]);
      const item=field.sharedItems.findIndex(item=>item===value);
      return member(value,item>=0?field.sharedItemTypes?.[item]:undefined);
    })),
  });
  let reference=context.reference;
  if(command.sourceRange!==undefined){
    if(cache.dynamicSource&&cache.dynamicSource.kind!=='empty')throw new Error('透视缓存的来源由动态数组或公式控制。');
    if(!refresh||scope&&!scope.refresh||typeof command.sourceRange!=='string'||cache.source.definedName)
      throw new Error('只能在工作表区域型缓存的完整刷新中调整源行数');
    const prior=bounds(reference),next=bounds(command.sourceRange);
    if(!next||!prior||next.end.column-next.start.column!==prior.end.column-prior.start.column||next.end.row<=next.start.row||
      (!command.isolate&&(next.start.row!==prior.start.row||next.start.column!==prior.start.column)))
      throw new Error('调整透视源时请保留原表头、全部字段和至少一行数据');
    reference=next.reference;
  }
  const data=refresh ? captureXlsxPivotSource(ast,{sourceSheetId:source.id,range:reference}) : fromCache();
  if(JSON.stringify(data.headers)!==JSON.stringify(cache.fields.map(field=>field.name)))
    throw new Error('The current source header row does not match this shared cache');
  if(data.records.some(record=>record.length!==data.headers.length)) throw new Error('The pivot cache records no longer match the source fields');
  const settings=refresh||command.grouping===undefined?currentGroup:command.grouping;
  const custom=settings?.unit==='selection'||settings?.unit==='range';
  if(custom&&!table.rowAxis.fields.includes(settings.field))throw Error('请先选择行标签。');
  if(settings&&!custom&&(!dateFields.includes(settings.field)||!pivotDateUnits.has(settings.unit)))
    throw new Error('Select a date field with valid calendar entries');
  const dated=new Set(cache.fields.flatMap(field=>field.sharedItemTypes?.includes('d')?[field.index]:[]));
  if(settings&&!custom)dated.add(settings.field);
  const dateSystem=xlsxCalendarSystem(ast.workbook);
  for(const row of data.records) for(const index of dated) {
    const item=requirePivot(row[index]);
    if (item.kind==='number'||settings?.field===index) row[index]=pivotDateValue(item,dateSystem);
  }
  const grouping=custom?planMemberGroup(settings,data.records):settings&&planPivotDateGrouping(settings.field,settings.unit,data.records);
  // A member's identity is its typed cache value. Rebuilding a dictionary may
  // change the ordinal even when the selected label itself is unchanged.
  const originalMembers=cache.fields.map(field=>field.sharedItems.map((item,i)=>member(item,field.sharedItemTypes?.[i])));
  const shared=scope&&!scope.refresh?originalMembers:data.headers.map((_,field)=>pivotMembers(data.records,field));
  const selections=scope?.refresh?refreshSelections(scope.updates,originalMembers,shared,pivotKey):undefined;
  const indexes=shared.map(members=>new Map(members.map((item,i)=>[pivotKey(item),i])));
  const cacheIndex=(field:number,value:PivotValue)=>{
    const index=indexes[field]?.get(pivotKey(value));
    if(index===undefined) throw new Error('The stored PivotTable axis member is unavailable in its shared cache');
    return index;
  };
  const rebind=(field:number,index: number,label: string)=>{
    if(!Number.isInteger(index)||index<0)throw new Error('请选择有效的'+label+'。');
    if(!originalMembers[field]?.length){
      if(!shared[field]?.[index])throw new Error('请选择有效的'+label+'。');
      return index;
    }
    const previous=originalMembers[field][index];
    const updated=previous&&indexes[field]?.get(pivotKey(previous));
    if(updated===undefined)throw new Error('原'+label+'已不存在，请先更改选择再刷新。');
    return updated;
  };
  const isolated=!!(refresh&&command.isolate&&command.sourceRange&&(reference!==cache.source.reference||command.separateCache===true)&&reports.length>1);
  const plans=reports.filter(report=>!isolated||report.table.id===table.id).map(report=>{
    const pivot=report.table;
    const changed=!scope&&!refresh&&pivot.id===table.id;
    const previous=bounds(report.location.reference);
    if(changed&&command.destination&&pivot.pageFields.length)throw new Error('移动前请先移除报表筛选字段。');
    const destination=changed&&command.destination?formatXlsxCellReference(parseXlsxCellReference(command.destination)):formatXlsxCellReference(previous.start);
    if(changed&&(command.rowField===null||command.valueField===null))
      throw new Error('Select different fields for pivot rows, columns, and values');
    const selectors={
      rowField:changed?command.rowField??0:requirePivot(pivot.rowAxis.fields[0]),
      columnField:changed?command.columnField??null:pivot.columnAxis.fields[0]??null,
      valueField:changed?command.valueField??1:report.measure.field,
      ...optionalField('subtotal', changed?command.subtotal:report.measure.subtotal),
    };
    if(report.measure.aggregationType && (selectors.valueField!==report.measure.field || selectors.subtotal!==report.measure.subtotal))
      throw new Error('透视表使用扩展汇总方式，无法直接更改来源字段或汇总函数。');
    if([selectors.rowField,selectors.columnField,selectors.valueField].some(i=>i!==null&&ignored(pivot.fields[i])))
      throw new Error('该兼容字段不参与透视表计算。');
    if(grouping?.field===selectors.valueField) throw new Error('A grouped date field can be used on a row or column axis');
    const original=reportSettings(pivot);
    const presentation={...original,...(changed?command.presentation:undefined)};
    if (changed && selectors.rowField!==pivot.rowAxis.fields[0]) {
      if(presentation.caption===original.caption)presentation.caption='';
      const defaults=pivot.fieldExtensions?.find(item=>item.role==='pivotTableDefinition16');
      if(defaults&&!pivot.fields[selectors.rowField]?.axis){
        if(command.presentation?.summary===undefined)presentation.summary=defaults.EnabledSubtotalsDefault?'auto':'none';
        if (command.presentation?.summaryTop === undefined) {
          if (defaults.SubtotalsOnTopDefault === undefined) delete presentation.summaryTop;
          else presentation.summaryTop = defaults.SubtotalsOnTopDefault;
        }
        if (command.presentation?.insertBlankRow === undefined) {
          if (defaults.InsertBlankRowDefault === undefined) delete presentation.insertBlankRow;
          else presentation.insertBlankRow = defaults.InsertBlankRowDefault;
        }
      }
      if(command.presentation?.repeatLabels===undefined){
        const view=pivot.fieldExtensions?.find(item=>item.role==='pivotTableDefinition');
        const field=pivot.fields[selectors.rowField];
        presentation.repeatLabels=field?.axis?field.repeatLabels===true:view?.fillDownLabelsDefault??false;
      }
    }
    if (changed && command.presentation)validateSettings(presentation,cache.fields,selectors,original);
    const request={...selectors,sheetId:report.destination.id,destination};
    const page=presentation.filter;
    if(page!==null && (!cache.fields[page]||[selectors.rowField,selectors.columnField,selectors.valueField].includes(page)))
      throw new Error('报表筛选字段不能和行、列或值字段重复。');
    if(page!==null && presentation.selected!==null)
      presentation.selected=rebind(page,presentation.selected,'报表筛选项');
    if(['difference','percent','percentDiff'].includes(presentation.showDataAs)&&grouping?.field!==presentation.baseField&&
       !pivotRelativeBase(presentation.baseItem))
      presentation.baseItem=rebind(presentation.baseField,presentation.baseItem,'透视基准项');
    const pageIndex=presentation.selected;
    const axisSelections=selections?.get(pivot.id)??(scope?.refresh?undefined:scope?.axisSelections)??new Map<number,Set<number>>();
    if(!scope||scope.refresh)for(const field of [selectors.rowField,selectors.columnField]){
      if(field===null||grouping?.field===field||!shared[field]||axisSelections.has(field))continue;
      const old=requirePivot(pivot.fields[field]);
      const selected=new Set(shared[field].keys());
      if(old.items.some(item=>item.hidden)){
        const previous=new Map(old.items.filter(item=>item.cacheIndex!==undefined)
          .map(item=>[pivotKey(requirePivot(originalMembers[field]?.[requirePivot(item.cacheIndex)])),!item.hidden]));
        for (const [i,value] of shared[field].entries())
          if(!(previous.get(pivotKey(value))??old.includeNewItemsInFilter))selected.delete(i);
        if(!selected.size)throw new Error('筛选的透视成员已不存在，请先清除筛选再刷新。');
      }
      axisSelections.set(field,selected);
    }
    const filters=[...axisSelections].filter(([field,items])=>items.size!==requirePivot(shared[field]).length);
    const accepts=scope?.refresh?undefined:scope?.includes;
    const include=(row: PivotValue[])=>(!accepts||accepts(row))&&
      filters.every(([field,items])=>items.has(cacheIndex(field,requirePivot(row[field]))))&&
      (page===null||pageIndex===null||cacheIndex(page,requirePivot(row[page]))===pageIndex);
    const records=filters.length||accepts||page!==null?data.records.filter(include):data.records;
    if(!records.length&&page!==null)throw new Error('该筛选组合没有匹配记录。');
    const config={table:pivot,data:{...data,records},shared,allRows:data.records,grouping,presentation,
      scope:{cacheIndex,axisSelections,cacheSize:(field:number)=>requirePivot(shared[field]).length}};
    const reportView=planNativeXlsxPivot(ast,request,cache.source.definedName&&pivot.dataFields[0]?.name?.includes('项:')
      ? {...config,localized:true}:config);
    if(reportView.blockers.length||reportView.collisions.length) throw new Error([
      ...reportView.blockers, ...reportView.collisions.slice(0,20).map(cell=>'Occupied pivot destination '+cell),
    ].join(' · '));
    const writes:ReportCell[]=reportView.rows.flatMap(row=>row.fields);
    const occupied=new Set(writes.map(cell=>cell.cell));
    if (page!==null || pivot.pageFields.length) {
      const {row,column}=previous.start;
      if(row<2)throw new Error('报表上方没有放置筛选字段的空间。');
      const cells=[0,1].map(i=>formatXlsxCellReference({row:row-1,column:column+i}));
      if (!pivot.pageFields.length && (report.destination.cells.some(item=>cells.includes(item.reference)&&(item.content||item.formula)) ||
        [...(report.destination.tables??[]),...(report.destination.mergedRanges??[])].some(item=>intersect(bounds(requirePivot(pivotStructureReference(item))),bounds(cells.join(':'))))))
        throw new Error('报表筛选位置已有数据，请先腾出报表上方一行。');
      const chosen=page===null||pageIndex===null?undefined:shared[page]?.[pageIndex];
      const labels=page===null?[]:[data.headers[page],pageIndex===null?'(全部)':display(chosen)];
      for(const [i,cell] of cells.entries())writes.push({cell,content:labels.length?
        {kind:'inlineString',value:{kind:'plain',text:requirePivot(labels[i])}}:{kind:'blank'}});
    }
    for(let row=previous.start.row;row<=previous.end.row;row++) for(let column=previous.start.column;column<=previous.end.column;column++){
      const cell=formatXlsxCellReference({row,column});
      if(!occupied.has(cell)) writes.push({cell,content:{kind:'blank'}});
      if(writes.length>100_000) throw new RangeError('The pivot output is too large for one update');
    }
    assertPivotWrites(ast,reportView.sheet,writes);
    return {...reportView.definition,records:data.records,presentation,writePresentation:changed,table:pivot,writes,range:bounds(reportView.destination)};
  });
  for(const [index,plan] of plans.entries()){
    if(plans.slice(0,index).some(other=>other.sheetId===plan.sheetId&&intersect(other.range,plan.range)))
      throw new Error('Updated PivotTables would overlap');
  }
  const newCacheId=isolated?Math.max(0,...catalog.pivotCacheDefinitions.map(c=>c.cacheId??0))+1:undefined;
  const [first,...others]=plans;
  return {cache,plans:[requirePivot(first),...others],...optionalField('newCacheId', newCacheId),preserveCache:Boolean(scope&&!scope.refresh),
    ...(scope?.refresh&&{controlUpdates:scope.updates})};
}
