import type { SpreadsheetEdit, SpreadsheetReadView, SpreadsheetSnapshot, XlsxWorksheetCellModel } from '../spreadsheet/spreadsheetTypes.js';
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
export function reportSettings(table: Record<string, any>) {
  const row=table.fields[table.rowAxis.fields[0]],measure=table.dataFields[0],page=table.pageFields[0];
  const column=table.fields[table.columnAxis.fields[0]];
  // Native data/page fields point into the report's items, while the editing
  // surface addresses members of the common cache (MS-OI29500 §2.1.752, §2.1.779).
  const member=(field: string,index: number)=>table.fields[field]?.items[index]?.cacheIndex??index;
  return {rowGrandTotals:table.rowGrandTotals,columnGrandTotals:table.columnGrandTotals,
    rowSort:row.sortType??'manual',columnSort:column?.sortType??'manual',
    showDrill:table.showDrill,showHeaders:table.showHeaders,repeatLabels:row.repeatLabels,layout:table.layout?.mode??'tabular',style:table.style,caption:row.name??'',
    summary:row.defaultSubtotal?'auto':row.subtotals[0]??'none',summaryTop:row.subtotalTop,
    showAll:row.showAll,insertBlankRow:row.insertBlankRow,insertPageBreak:row.insertPageBreak,
    showDataAs:measure.showDataAs,baseField:measure.baseField,baseItem:member(measure.baseField,measure.baseItem),numberFormatId:measure.numberFormatId??0,
    filter:page?.field??null,selected:member(page?.field,page?.selected)??null};
}
function validateSettings(edit: SpreadsheetEdit,fields: Record<string, any>,selectors: Record<string, any>,original: Record<string, any>) {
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
const scalar=(value: number | boolean | string)=>value===null||value===undefined ? {kind:'blank'}
  : typeof value==='number' ? {kind:'number',value}
    : typeof value==='boolean' ? {kind:'boolean',value}
      : typeof value==='string' ? {kind:'text',value} : value;
const bounds=(reference: string)=>parseXlsxCellRangeReference(reference);
const intersect=(a: Record<string, any>,b: XlsxCellRangeReference)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;

function findReport(ast: SpreadsheetReadView,request: Record<string, any>) {
  const sheet=ast.worksheets.get(request.sheetId);
  const catalog=ast.workbook.advancedData;
  if(!sheet||sheet.opaqueSource) return {error:'Pivot worksheet is not available'};
  const position=typeof request.cell==='string'?parseXlsxCellReference(request.cell):undefined;
  const table=catalog?.pivotTables.find((item: Record<string, any>)=>{
    if(item.sourcePart!==sheet.partPath) return false;
    if(request.pivotId!==undefined) return item.id===request.pivotId;
    const area=position&&item.location&&bounds(item.location.reference);
    if(area&&item.pageFields.length===1&&position.row===area.start.row-2&&position.column>=area.start.column&&
       position.column<=area.start.column+1&&catalog.pivotCacheDefinitions.some((c: Record<string, any>)=>c.cacheId===item.cacheId&&c.source.kind==='external'))return true;
    return area && position.row>=area.start.row && position.row<=area.end.row
      && position.column>=area.start.column&&position.column<=area.end.column;
  });
  if(!table) return {error:'Select a PivotTable on the current worksheet'};
  const cache=catalog.pivotCacheDefinitions.find((item: Record<string, unknown>)=>item.cacheId===table.cacheId&&(!table.cachePartPath||table.cachePartPath===item.partPath));
  return {table,cache,catalog};
}

function locate(ast: SpreadsheetReadView,request: Record<string, any>,scope?: Record<string, any>) {
  const report=findReport(ast,request);
  if(report.error) return report;
  const {table,catalog}=report;
  let {cache}=report;
  if(cache?.dynamicSource||cache?.source.definedName){
    const binding=effectivePivotSource(ast as Parameters<typeof effectivePivotSource>[0],cache);
    if(!binding)return {error:'无法将透视缓存扩展来源解析为本地工作表区域。'};
    cache={...cache,source:binding};
  }
  if(cache&&cacheBlocked(cache)&&(!scope||scope.refresh))return {error:'透视缓存要求未支持的刷新功能。'};
  const source=cache&&[...ast.worksheets.values()].find(item=>item.name===cache.source.sheetName&&!item.opaqueSource);
  if(!cache||!source||cache.source.kind!=='worksheet'||!cache.source.reference||!cache.records
      ||cache.calculatedItems.length||(!scope&&cache.extensionCacheId!==undefined)
      ||scope&&scope.cachePart!==cache.partPath
      ||cache.fields.some((field: Record<string, unknown>)=>field.formula||!field.databaseField))
    return {error:'This pivot cache needs an unsupported connection or calculated field'};
  const grouped=cache.fields.filter((field: Record<string, unknown>)=>field.group);
  const first=grouped[0];
  if(scope&&first||grouped.length>1||first&&(first.group.base!==first.index||first.group.parent!==undefined
      ||!pivotDateUnits.has(first.group.range?.kind)&&first.group.range?.kind!=='range'&&!first.group.members.length))
    return {error:'This pivot cache uses an unsupported native grouping layout'};
  let grouping=null;
  if(first){
    const g=first.group;
    if(g.members.length){
      const index=g.members.find((i: unknown)=>g.members.indexOf(i)!==g.members.lastIndexOf(i));
      if(index===undefined)return {error:'无法识别离散分组成员。'};
      grouping={field:first.index,unit:'selection',name:g.items[index],members:first.sharedItems.filter((_: unknown,i: number)=>g.members[i]===index).map(String)};
    }else grouping={field:first.index,unit:g.range.kind,...(g.range.kind==='range'?{start:g.range.start,end:g.range.end,interval:g.range.interval}:{})};
  }
  const dateFields=findPivotDateFields(source,bounds(cache.source.reference),cache.fields);
  const related=catalog.pivotTables.filter((item: Record<string, any>)=>item.cacheId===cache.cacheId&&(!item.cachePartPath||item.cachePartPath===cache.partPath)
    &&(!scope||scope.pivots.has(item.id)));
  const reports=[];
  for(const view of related){
    const destination=[...ast.worksheets.values()].find(item=>item.partPath===view.sourcePart&&!item.opaqueSource);
    const measure=view.dataFields[0];
    const authorship=catalog?.pivotLinks;
    const chart=authorship?.charts.some((link: Record<string, any>)=>link.worksheetPivot&&link.name?.toLowerCase()===view.name.toLowerCase());
    const interactive=[...(authorship?.slicers??[]),...(authorship?.timelines??[])]
      .some(link=>link.partPath!==scope?.controlPart&&!scope?.controls?.some((c: Record<string, any>)=>c.partPath===link.partPath)&&link.references.some((reference: Record<string, any>)=>reference.name.toLowerCase()===view.name.toLowerCase()));
    if(view.subtotalExtensions?.some((e: Record<string, any>)=>e.element!=='pivotAreaReferenceSubtotals'&&e.subtotals.length))
      return {error:'当前透视表需要保留扩展小计的位置，不能重建字段。'};
    if(unsupportedRefresh(view))return {error:'当前透视表包含需要保留的版本或筛选设置，无法重建。'};
    if(pivotLocked(destination?.protection))return {error:'工作表受保护，无法修改关联数据透视表。',code:'XLSX_PROTECTED'};
    if(!destination||!view.location||view.rowAxis.fields.length!==1||view.columnAxis.fields.length>1
        ||view.pageFields.length>1||view.dataFields.length!==1||(!totals.has(measure?.subtotal)&&!isPivotAggregation(measure?.aggregationType))||!displays.has(measure.showDataAs)
        ||[...view.rowAxis.fields,...view.columnAxis.fields,...view.pageFields.map((f: Record<string, unknown>)=>f.field),measure.field].some(i=>view.fields[i]?.ignored)
        ||scope&&!scope.refresh&&![...view.rowAxis.fields,...view.columnAxis.fields].includes(scope.field)
        ||view.fields.some((field: Record<string, any>)=>field.items.some((item: Record<string, any>)=>item.detailsHidden||item.hidden&&field.index!==scope?.field
          &&!scope?.axisSelections?.has(field.index)
          &&(scope&&!scope.refresh||cache.fields[field.index]?.group||![...view.rowAxis.fields,...view.columnAxis.fields].includes(field.index))))
        ||view.chartFormats?.length||chart||interactive) return {error:'This workbook has a linked or advanced PivotTable layout'};
    reports.push({table:view,destination,measure});
  }
  if(!reports.length||scope&&reports.length!==scope.pivots.size) return {error:'The control references unavailable PivotTables'};
  return {table,cache,source,reports,dateFields,grouping};
}

// Locally imported query reports have no worksheet source. Only rearrange
// their native cached values. Never use a connection path to fetch new data.
function queryReport(ast: SpreadsheetReadView,request: Record<string, any>){
  const {table,cache,catalog}=findReport(ast,request);
  if(cache?.source.kind!=='external'||!cache.records||cache.source.connectionId===undefined)return;
  const sources=ast.workbook.connections?.filter((c: Record<string, unknown>)=>c.connectionId===cache.source.connectionId&&!c.deleted);
  if(sources?.length!==1||!localSourceKind(sources[0].localSpec)||sources[0].refreshOnLoad||
    cache.invalid||!cache.saveData||cache.refreshOnLoad||cacheBlocked(cache))return;
  const fields=cache.fields,rows=cache.records.rows;
  const page=table.pageFields[0],filter=page?.field??null;
  if(!table.location||table.fields.length!==fields.length||fields.length<2||!rows.length||
     rows.length!==cache.records.count||rows.length!==cache.recordCount||
     (rows.length+1)*fields.length>50000||rows.some((row: any)=>row.length!==fields.length)||
     fields.some((f: Record<string, unknown>)=>f.group||f.formula||!f.databaseField)||cache.calculatedItems.length||
     catalog.pivotTables.filter((t: Record<string, unknown>)=>t.cacheId===cache.cacheId).length!==1||
     table.rowAxis.fields.length>1||table.columnAxis.fields.length>1||table.pageFields.length>1||
     table.dataFields.length>1||table.dataFields[0]?.aggregationType||cache.extensionCacheId!==undefined||
     table.fields.some((f: Record<string, any>)=>f.items.some((i: Record<string, any>)=>i.detailsHidden||i.hidden&&f.index!==filter&&
       (f.axis||!f.properties?.multipleItemSelectionAllowed||table.dataFields.some((m: Record<string, any>)=>m.field===f.index)))))return;
  let selected=null;
  if(page){
    if(!fields[filter]||bounds(table.location.reference).start.row<3||
       [...table.rowAxis.fields,...table.columnAxis.fields,table.dataFields[0]?.field].includes(filter))return;
    const items=table.fields[filter].items;
    if(page.selected!=null)selected=[items[page.selected]?.cacheIndex];
    else if(items.some((i: Record<string, unknown>)=>i.hidden))selected=items.filter((i: Record<string, unknown>)=>!i.hidden&&i.cacheIndex!=null).map((i: Record<string, unknown>)=>i.cacheIndex);
    if(selected&&(!selected.length||selected.some((i: any)=>!Number.isInteger(i)||i<0||i>=fields[filter].sharedItems.length)))return;
  }
  // Bind the picker to this exact report and the cache the user inspected.
  // A stale field index must not target a replacement source or layout.
  const digest=createHash('sha256').update(JSON.stringify([table.id,table.location.reference,table.cacheId,
    table.rowAxis.fields,table.columnAxis.fields,table.dataFields,filter,selected,cache.source.connectionId,
    sources[0].localSpec,fields.map((f: Record<string, unknown>)=>[f.name,f.sharedItems,f.sharedItemTypes]),rows])).digest('hex');
  return {table,cache,fields,rows,digest,filter,selected};
}

function reviseQueryReport(ast: SpreadsheetReadView,command: SpreadsheetEdit){
  const info=queryReport(ast,command);
  if(!info||command.kind!=='sheet.revisePivotFields'||command.pivotId!==info.table.id)
    throw Error('请重新选择本地查询透视表。');
  const {table,cache,fields,rows}=info;
  if(command.queryFields?.digest!==info.digest)throw Error('查询缓存或布局已变化，请重新选择透视表。');
  const {row,column,value,subtotal,filter=null,selected=null}=command.queryFields??{};
  if([row,column,value,filter].some(i=>i!==null&&(!Number.isInteger(i)||!fields[i]))||!totals.has(subtotal)||
    filter!==null&&[row,column,value].includes(filter))
    throw Error('请选择有效的本地透视表字段。');
  if(selected!==null&&(!Array.isArray(selected)||!selected.length||filter===null||
    selected.some(i=>!Number.isInteger(i)||i<0||i>=fields[filter].sharedItems.length)||new Set(selected).size!==selected.length))
    throw Error('请选择有效的报表筛选项。');
  const previous=bounds(table.location.reference);
  // A page field occupies two cells above the report, with a one-row gap.
  // External shifts the body only when it starts too high; removing a page field
  // clears its cells but does not pull other cells back up through the gap.
  const origin={...previous.start,row:Math.max(1,previous.start.row-2)};
  const pageCells=filter===null&&info.filter===null?[]:
    [0,1].map(delta=>formatXlsxCellReference({...origin,column:origin.column+delta}));
  const ownedPage=new Set(info.filter!==null?pageCells:[]);
  const data={source:cache.source,headers:fields.map((f: Record<string, any>)=>f.name),records:rows.map((r: any[])=>r.map(scalar))};
  const target={sheetId:command.sheetId,destination:formatXlsxCellReference(filter===null?previous.start:{...origin,row:origin.row+2}),
    rowField:row,columnField:column,valueField:value,subtotal};
  const shared=fields.map((f: Record<string, any>)=>f.sharedItems.map(scalar));
  const keys=shared.map((items: any[])=>new Map(items.map((v: any,i: number)=>[pivotKey(v),i])));
  const scope={axisSelections:new Map(),cacheIndex:(field: string,v: any)=>{
    const index=keys[field].get(pivotKey(v));
    if(index===undefined)throw Error('透视缓存与字段不一致。');
    return index;
  }};
  const selection=selected&&new Set(selected);
  if(selection){
    data.records=data.records.filter((r: any)=>selection.has(scope.cacheIndex(filter,r[filter])));
    if(!data.records.length)throw Error('报表筛选项没有匹配的记录。');
  }
  const report=planNativeXlsxPivot(ast,target,{table,data,shared,scope});
  if(report.blockers.length)throw Error(report.blockers.join(' · '));
  if(report.collisions.length)throw Error('目标区域已有数据，请先腾出 '+report.collisions[0]);
  const writes=report.rows.flatMap(r=>r.fields.map(({cell,content}: Record<string, any>)=>({cell,content})));
  if(filter!==null){
    const area={start:origin,end:{...origin,column:origin.column+1}};
    for(const structure of [...report.sheet.mergedRanges??[],...report.sheet.tables??[],
      ...ast.workbook.advancedData.pivotTables.filter((t: Record<string, unknown>)=>t.id!==table.id&&t.sourcePart===report.sheet.partPath)]){
      const ref=structure.reference??structure.range??structure.location?.reference;
      if(ref&&intersect(area,bounds(ref)))throw Error('报表筛选区与其他工作表结构重叠。');
    }
    const all=fields[filter].sharedItems;
    const members=all.map((v: unknown,i: number)=>i).sort((a: any,b: any)=>String(all[a]).localeCompare(String(all[b]),undefined,{numeric:true}));
    const visible=members.filter((i: unknown)=>!selection||selection.has(i));
    const hidden=members.filter((i: unknown)=>selection&&!selection.has(i));
    report.definition.queryPage={filter,members,hidden:new Set(hidden)};
    const label=!hidden.length?'(全部)':visible.length===1?String(all[visible[0]]??'(空白)'):'(多项)';
    for(const [index,text] of [fields[filter].name,label].entries())
      writes.push({cell:pageCells[index],content:{kind:'inlineString',value:{kind:'plain',text}}});
  }else report.definition.queryPage={filter:null};
  const occupied=new Set(writes.map(w=>w.cell));
  for(const cell of ownedPage)if(!occupied.has(cell))writes.push({cell,content:{kind:'blank'}});
  for(let r=previous.start.row;r<=previous.end.row;r++)for(let c=previous.start.column;c<=previous.end.column;c++){
    const cell=formatXlsxCellReference({row:r,column:c});
    if(!occupied.has(cell))writes.push({cell,content:{kind:'blank'}});
    if(writes.length>100000)throw Error('原透视表区域过大。');
  }
  const empty=!table.rowAxis.fields.length&&!table.columnAxis.fields.length&&!table.dataFields.length;
  for(const cell of report.sheet.cells){
    const inside=cell.row>=previous.start.row&&cell.row<=previous.end.row&&cell.column>=previous.start.column&&cell.column<=previous.end.column;
    if(!inside&&!ownedPage.has(cell.reference)&&!(filter!==null&&pageCells.includes(cell.reference)))continue;
    if(cell.formula||cell.formulaMembership||cell.metadata||!ownedPage.has(cell.reference)&&(!inside||empty)&&cell.content&&cell.content.kind!=='blank')
      throw Error('原透视表区域含有其他数据，请先检查。');
  }
  assertPivotWrites(ast as Parameters<typeof assertPivotWrites>[0],report.sheet as Parameters<typeof assertPivotWrites>[1],writes);
  return {cache,preserveCache:true,queryRows:report.rows.map(r=>r.fields.map((f: Record<string, unknown>)=>f.value)),
    plans:[{...report.definition,table,writes,writePresentation:true}]};
}

export function readXlsxPivotRevision(ast: SpreadsheetSnapshot,request: Record<string, any>) {
  const query=queryReport(ast,request);
  if(query){
    const {table,cache,fields,rows}=query;
    const {start,end}=bounds(table.location.reference);
    const range=query.filter===null?table.location.reference:formatXlsxCellReference({...start,row:start.row-2})+':'+
      formatXlsxCellReference({...end,column:Math.max(end.column,start.column+1)});
    return {query:true,id:table.id,name:table.name,range,cacheId:cache.cacheId,digest:query.digest,
      filter:query.filter,selected:query.selected,filterItems:fields[query.filter]?.sharedItems.map((v: unknown)=>String(v??'(空白)'))??[],
      fields:fields.map(({index,name}: Record<string, any>)=>({index,name,numeric:rows.some((r: any)=>typeof r[index]==='number')})),
      rows:table.rowAxis.fields[0]??null,columns:table.columnAxis.fields[0]??null,
      values:table.dataFields[0]?.field??null,subtotal:table.dataFields[0]?.subtotal??'sum',records:rows.length};
  }
  const info=locate(ast,request);
  if(info.error) return {error:info.error};
  const {table,cache,reports,dateFields,grouping}=info as Record<string, any>;
  const measure=table.dataFields[0];
  return {id:table.id,name:table.name,range:table.location.reference,cacheId:cache.cacheId,cachePart:cache.partPath,
    presentation:reportSettings(table),
    fields:cache.fields.map(({index,name,sharedItems}: Record<string, any>)=>{
      const items=sharedItems.length?sharedItems.map(scalar):pivotMembers(cache.records.rows.map((row: any)=>[scalar(row[index])]),0);
      return {index,name,items:items.map((item: Record<string, unknown>)=>String(item.value??item.code??'(空白)'))};
    }),rows:table.rowAxis.fields[0],columns:table.columnAxis.fields[0]??null,
    values:measure.field,subtotal:measure.subtotal,records:cache.records.count,dependentReports:reports.map((report: Record<string, any>)=>report.table.name),
    dateFields,grouping};
}

function fieldFilterContext(ast: SpreadsheetSnapshot,request: Record<string, any>) {
  const report=findReport(ast,request);
  if(report.error) return report;
  const {table,cache}=report;
  if(!cache) return {error:'This PivotTable cache is unavailable'};
  const axes=[...table.rowAxis.fields,...table.columnAxis.fields].filter(index=>index>=0);
  const chart=report.catalog.pivotLinks?.charts.some((link: Record<string, any>)=>link.worksheetPivot && link.name.toLowerCase()===table.name.toLowerCase());
  const hierarchy=(chart || table.rowAxis.fields.length>1 || table.rowAxis.fields.some((index: number)=>cache.fields[index]?.group))
    && canRebuildPivotRows(table,cache);
  const fields=axes.map(index=>{
    const field=cache.fields[index];
    return hierarchy && field?.group ? {...field,sharedItems:field.group.items} : field;
  });
  if(!fields.length||fields.some(field=>!field?.sharedItems.length))
    return {error:'This PivotTable has no available filter members'};
  const axisSelections=new Map(fields.map(field=>{
    const hidden=new Set(table.fields[field.index]?.items.filter((item: Record<string, unknown>)=>item.hidden).map((item: Record<string, unknown>)=>item.cacheIndex));
    return [field.index,new Set(Array.from(field.sharedItems.keys()).filter(index=>!hidden.has(index)))];
  }));
  const controls=(report.catalog.pivotLinks?.slicers??[]).filter((link: Record<string, any>)=>link.kind==='tabular'
    &&link.extensionCacheId===cache.extensionCacheId&&link.references.some((ref: Record<string, any>)=>ref.name.toLowerCase()===table.name.toLowerCase()));
  if(!hierarchy){
    for(const control of controls){
      const field=cache.fields.find((f: Record<string, any>)=>f.name.toLowerCase()===control.field.toLowerCase());
      if(!field||axisSelections.has(field.index))continue;
      fields.push(field);
      axisSelections.set(field.index,new Set(control.items.filter((i: Record<string, unknown>)=>i.selected).map((i: Record<string, unknown>)=>i.index)));
    }
  }
  const timeline=fields.length===1 && report.catalog.pivotLinks?.timelines.find((link: Record<string, any>)=>
    link.singleRange && link.bounds && link.views.length && link.field===fields[0].name
      && report.catalog.pivotCacheDefinitions.some((entry: Record<string, any>)=>entry.timelineData&&entry.extensionCacheId===link.extensionCacheId
          &&timelineSourceKey(cache.source)===timelineSourceKey(entry.source))
      && link.references.some((ref: Record<string, any>)=>ref.name.toLowerCase()===table.name.toLowerCase()
          &&ref.sheetId===ast.workbook.sheets.find(s=>s.partPath===table.sourcePart)?.sheetId));
  if(timeline?.selection) {
    const {start,end}=timeline.selection;
    axisSelections.set(axes[0],new Set(fields[0].sharedItems.flatMap((item: unknown,index: number)=>{
      const date=timelineInstant(String(item));
      return date>=timelineInstant(start) && date<=timelineInstant(end) ? [index] : [];
    })));
  }
  const scope={cachePart:cache.partPath,pivots:new Set([table.id]),field:axes[0],axisSelections,hierarchy,controls,timeline,
    controlPart:timeline?.partPath??controls[0]?.partPath};
  if (pivotLocked(ast.worksheets.get(request.sheetId).protection)) return {error:'This PivotTable is protected',code:'XLSX_PROTECTED'};
  const checked=(hierarchy ? {} : locate(ast,request,scope)) as Record<string, any>;
  return checked.error ? checked : {table,fields,scope};
}

export function readXlsxPivotFieldFilter(ast: SpreadsheetSnapshot,request: Record<string, any>) {
  const context=fieldFilterContext(ast,request) as Record<string, any>;
  if(context.error) return {error:context.error};
  const {table,fields,scope}=context;
  return {id:table.id,name:table.name,fields:fields.map((field: Record<string, any>)=>({
    index:field.index,name:table.fields[field.index]?.name??field.name,contiguousDates:Boolean(scope.timeline),
    items:field.sharedItems.map((item: Record<string, any>,index: number)=>({index,selected:scope.axisSelections.get(field.index).has(index),
      label:item==null?null:item.kind==='error'?item.code:String(item)})),
  }))};
}

export function planXlsxPivotFieldFilter(ast: SpreadsheetSnapshot,command: SpreadsheetEdit) {
  const context=fieldFilterContext(ast,command) as Record<string, any>;
  if(context.error) throw Object.assign(new Error(context.error),{code:context.code});
  const {fields,scope}=context;
  if(!Array.isArray(command.filters)||!command.filters.length||command.filters.length>fields.length)
    throw new Error('Select a PivotTable field to filter');
  const seen=new Set();
  let changed=false;
  for(const selection of command.filters){
    const {field:index,items}=selection??{};
    const field=fields.find((item: Record<string, unknown>)=>item.index===index);
    const previous=scope.axisSelections.get(index);
    const next=Array.isArray(items) ? new Set(items) : new Set();
    if(!field||seen.has(index)||!next.size||next.size!==items.length
        ||[...next].some(id=>!Number.isInteger(id)||id<0||id>=field.sharedItems.length))
      throw new Error('Select at least one available PivotTable field member');
    seen.add(index);
    if(next.size!==previous.size||[...next].some(id=>!previous.has(id))) changed=true;
    scope.axisSelections.set(index,next);
  }
  if (!changed && !command.controlPart) return;
  if (scope.timeline) {
    const control=scope.timeline,view=control.views[0],field=fields[0];
    const selected=scope.axisSelections.get(field.index);
    const days=field.sharedItems.map((item: unknown,i: number)=>field.sharedItemTypes?.[i]==='d'?timelineDay(String(item)):'');
    const chosen=days.filter((_: unknown,index: number)=>selected.has(index)).sort();
    const start=chosen[0],end=chosen.at(-1);
    if(days.some((day: any,index: number)=>!selected.has(index)&&day>=start&&day<=end))
      throw new Error('请选择连续的时间线日期范围。');
    return {timeline:{sheetId:ast.workbook.sheets.find(sheet=>sheet.partPath===view.sheetPart)?.id,
      cachePart:control.partPath,name:view.name,start,end}};
  }
  const controls=scope.controls.filter((control: Record<string, any>)=>fields.some((field: Record<string, any>)=>seen.has(field.index)
    &&field.name.toLowerCase()===control.field.toLowerCase()));
  return {table:context.table,scope,fields,controls,
    plan:scope.hierarchy ? undefined : planXlsxPivotRevision(ast,command,scope)};
}

export function planXlsxPivotRevision(ast: SpreadsheetReadView,command: SpreadsheetEdit,scope?: Record<string, any>) {
  if(command.queryFields!==undefined)return reviseQueryReport(ast,command);
  if(!scope&&command.kind==='sheet.refreshPivotCache'){
    const source=findReport(ast,command);
    if(!source.error)scope=linkedRefresh(source.cache,source.catalog,ast.workbook.sheets);
    if(scope&&command.isolate)throw new Error('请先断开切片器或时间线，再单独调整数据源。');
  }
  const context=locate(ast,command,scope);
  if(context.error) throw Object.assign(new Error(context.error),{code:(context as Record<string, any>).code});
  const {table,cache,source,reports,dateFields,grouping:currentGroup}=context as Record<string, any>;
  const refresh=command.kind==='sheet.refreshPivotCache';
  // A cache rebuild would leave the associated rich records at their old
  // row indexes. A filter that reuses the cache may still be changed.
  if ((!scope || scope.refresh) && ast.workbook.extensions?.pivotRich?.items.some(
    (info: Record<string, unknown>)=>info.partPath===cache.partPath && info.recordsId!==undefined))
    throw new Error('该透视缓存含独立的富值记录，无法在保留对应关系的同时重建缓存。');
  const fromCache=() => ({
    source, range:bounds(cache.source.reference), headers:cache.fields.map((field: Record<string, unknown>)=>field.name),
    records:cache.records.rows.map((row: any[])=>row.map((value: any,index: number)=>{
      const field=cache.fields[index];
      const item=field?.sharedItems.findIndex((item: unknown)=>item===value);
      return item>=0&&field.sharedItemTypes?.[item]==='d'?{kind:'date',value}:scalar(value);
    })),
  });
  let reference=cache.source.reference;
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
  if(JSON.stringify(data.headers)!==JSON.stringify(cache.fields.map((field: Record<string, unknown>)=>field.name)))
    throw new Error('The current source header row does not match this shared cache');
  if(data.records.some((record: any)=>record.length!==data.headers.length)) throw new Error('The pivot cache records no longer match the source fields');
  const settings=refresh||command.grouping===undefined?currentGroup:command.grouping;
  const custom=['selection','range'].includes(settings?.unit);
  if(custom&&!table.rowAxis.fields.includes(settings.field))throw Error('请先选择行标签。');
  if(settings&&!custom&&(!dateFields.includes(settings.field)||!pivotDateUnits.has(settings.unit)))
    throw new Error('Select a date field with valid calendar entries');
  const dated=new Set(cache.fields.flatMap((field: Record<string, any>)=>field.sharedItemTypes?.includes('d')?[field.index]:[]));
  if(settings&&!custom)dated.add(settings.field);
  const dateSystem=xlsxCalendarSystem(ast.workbook);
  for(const row of data.records) for(const index of dated) {
    if (row[index as string].kind==='number'||settings?.field===index) row[index as string]=pivotDateValue(row[index as string],dateSystem);
  }
  const grouping=custom?planMemberGroup(settings,data.records):settings&&planPivotDateGrouping(settings.field,settings.unit,data.records);
  // A member's identity is its typed cache value. Rebuilding a dictionary may
  // change the ordinal even when the selected label itself is unchanged.
  const originalMembers=cache.fields.map((field: Record<string, any>)=>field.sharedItems.map((item: any,i: number)=>
    field.sharedItemTypes?.[i]==='d'?{kind:'date',value:item}:scalar(item)));
  const shared=scope&&!scope.refresh?originalMembers:data.headers.map((_: unknown,field: number)=>pivotMembers(data.records,field));
  const selections=scope?.refresh?refreshSelections(scope.updates,originalMembers,shared,pivotKey):undefined;
  const indexes=shared.map((members: any[])=>new Map(members.map((item: any,i: number)=>[pivotKey(item),i])));
  const cacheIndex=(field: string,value: any)=>{
    const index=indexes[field]?.get(pivotKey(value));
    if(index===undefined) throw new Error('The stored PivotTable axis member is unavailable in its shared cache');
    return index;
  };
  const rebind=(field: string,index: number,label: string)=>{
    if(!Number.isInteger(index)||index<0)throw new Error('请选择有效的'+label+'。');
    if(!originalMembers[field]?.length){
      if(!shared[field]?.[index])throw new Error('请选择有效的'+label+'。');
      return index;
    }
    const previous=originalMembers[field][index];
    const updated=previous&&indexes[field].get(pivotKey(previous));
    if(updated===undefined)throw new Error('原'+label+'已不存在，请先更改选择再刷新。');
    return updated;
  };
  const isolated=!!(refresh&&command.isolate&&command.sourceRange&&(reference!==cache.source.reference||command.separateCache===true)&&reports.length>1);
  const plans=reports.filter((report: Record<string, any>)=>!isolated||report.table.id===table.id).map((report: Record<string, any>)=>{
    const pivot=report.table;
    const changed=!scope&&!refresh&&pivot.id===table.id;
    const previous=bounds(pivot.location.reference);
    if(changed&&command.destination&&pivot.pageFields.length)throw new Error('移动前请先移除报表筛选字段。');
    const destination=changed&&command.destination?formatXlsxCellReference(parseXlsxCellReference(command.destination)):formatXlsxCellReference(previous.start);
    const selectors={
      rowField:changed?command.rowField:pivot.rowAxis.fields[0],
      columnField:changed?command.columnField:pivot.columnAxis.fields[0]??null,
      valueField:changed?command.valueField:report.measure.field,
      subtotal:changed?command.subtotal:report.measure.subtotal,
    };
    if(report.measure.aggregationType && (selectors.valueField!==report.measure.field || selectors.subtotal!==report.measure.subtotal))
      throw new Error('透视表使用扩展汇总方式，无法直接更改来源字段或汇总函数。');
    if([selectors.rowField,selectors.columnField,selectors.valueField].some(i=>pivot.fields[i]?.ignored))
      throw new Error('该兼容字段不参与透视表计算。');
    if(grouping?.field===selectors.valueField) throw new Error('A grouped date field can be used on a row or column axis');
    const original=reportSettings(pivot);
    const presentation={...original,...(changed?command.presentation:undefined)};
    if (changed && selectors.rowField!==pivot.rowAxis.fields[0]) {
      if(presentation.caption===original.caption)presentation.caption='';
      const defaults=pivot.fieldExtensions?.find((item: Record<string, any>)=>item.role==='pivotTableDefinition16');
      if(defaults&&!pivot.fields[selectors.rowField]?.axis){
        if(command.presentation?.summary===undefined)presentation.summary=defaults.EnabledSubtotalsDefault?'auto':'none';
        if(command.presentation?.summaryTop===undefined)presentation.summaryTop=defaults.SubtotalsOnTopDefault;
        if(command.presentation?.insertBlankRow===undefined)presentation.insertBlankRow=defaults.InsertBlankRowDefault;
      }
      if(command.presentation?.repeatLabels===undefined){
        const view=pivot.fieldExtensions?.find((item: Record<string, any>)=>item.role==='pivotTableDefinition');
        const field=pivot.fields[selectors.rowField];
        presentation.repeatLabels=field?.axis?field.repeatLabels:view?.fillDownLabelsDefault??false;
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
    const axisSelections=selections?.get(pivot.id)??scope?.axisSelections??new Map();
    if(!scope||scope.refresh)for(const field of [selectors.rowField,selectors.columnField]){
      if(field===null||grouping?.field===field||!shared[field]||axisSelections.has(field))continue;
      const old=pivot.fields[field];
      const selected=new Set(shared[field].keys());
      if(old.items.some((item: Record<string, unknown>)=>item.hidden)){
        const previous=new Map(old.items.filter((item: Record<string, unknown>)=>item.cacheIndex!==undefined)
          .map((item: Record<string, any>)=>[pivotKey(originalMembers[field][item.cacheIndex]),!item.hidden]));
        for (const [i,value] of shared[field].entries())
          if(!(previous.get(pivotKey(value))??old.includeNewItemsInFilter))selected.delete(i);
        if(!selected.size)throw new Error('筛选的透视成员已不存在，请先清除筛选再刷新。');
      }
      axisSelections.set(field,selected);
    }
    const filters=[...axisSelections].filter(([field,items])=>items.size!==shared[field].length);
    const include=(row: Record<string, any>)=>(!scope?.includes||scope.includes(row))&&
      filters.every(([field,items])=>items.has(cacheIndex(field,row[field])))&&
      (page===null||pageIndex===null||cacheIndex(page,row[page])===pageIndex);
    const records=filters.length||scope?.includes||page!==null?data.records.filter(include):data.records;
    if(!records.length&&page!==null)throw new Error('该筛选组合没有匹配记录。');
    const config={table:pivot,data:{...data,records},shared,allRows:data.records,grouping,presentation,
      scope:{field:scope?.field,cacheIndex,axisSelections,cacheSize:(field: string)=>shared[field].length}};
    const reportView=planNativeXlsxPivot(ast,request,cache.source.definedName&&pivot.dataFields[0]?.name?.includes('项:')
      ? {...config,localized:true}:config);
    reportView.definition.records=data.records;
    if(reportView.blockers.length||reportView.collisions.length) throw new Error([
      ...reportView.blockers, ...reportView.collisions.slice(0,20).map(cell=>'Occupied pivot destination '+cell),
    ].join(' · '));
    const writes=reportView.rows.flatMap(row=>row.fields);
    const occupied=new Set(writes.map(cell=>cell.cell));
    if (page!==null || pivot.pageFields.length) {
      const {row,column}=previous.start;
      if(row<2)throw new Error('报表上方没有放置筛选字段的空间。');
      const cells=[0,1].map(i=>formatXlsxCellReference({row:row-1,column:column+i}));
      if (!pivot.pageFields.length && (report.destination.cells.some((item: XlsxWorksheetCellModel)=>cells.includes(item.reference)&&(item.content||item.formula)) ||
        [...(report.destination.tables??[]),...(report.destination.mergedRanges??[])].some(item=>intersect(bounds(item.range??item.reference),bounds(cells.join(':'))))))
        throw new Error('报表筛选位置已有数据，请先腾出报表上方一行。');
      const chosen=page===null?null:shared[page][pageIndex];
      const labels=page===null?[]:[data.headers[page],pageIndex===null?'(全部)':String(chosen?.value??chosen?.code??'(空白)')];
      for(const [i,cell] of cells.entries())writes.push({cell,content:labels.length?
        {kind:'inlineString',value:{kind:'plain',text:labels[i]}}:{kind:'blank'}});
    }
    for(let row=previous.start.row;row<=previous.end.row;row++) for(let column=previous.start.column;column<=previous.end.column;column++){
      const cell=formatXlsxCellReference({row,column});
      if(!occupied.has(cell)) writes.push({cell,content:{kind:'blank'}});
      if(writes.length>100_000) throw new RangeError('The pivot output is too large for one update');
    }
    assertPivotWrites(ast as Parameters<typeof assertPivotWrites>[0],reportView.sheet as Parameters<typeof assertPivotWrites>[1],writes);
    return {...reportView.definition,presentation,writePresentation:changed,table:pivot,writes,range:bounds(reportView.destination)};
  });
  for(const [index,plan] of plans.entries()){
    if(plans.slice(0,index).some((other: Record<string, any>)=>other.sheetId===plan.sheetId&&intersect(other.range,plan.range)))
      throw new Error('Updated PivotTables would overlap');
  }
  const newCacheId=isolated?Math.max(0,...ast.workbook.advancedData.pivotCacheDefinitions.map((c: Record<string, unknown>)=>c.cacheId??0))+1:undefined;
  return {cache,plans,newCacheId,preserveCache:Boolean(scope&&!scope.refresh),
    ...(scope?.refresh&&{controlUpdates:scope.updates})};
}
