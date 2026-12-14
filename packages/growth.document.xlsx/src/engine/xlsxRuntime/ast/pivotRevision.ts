// @ts-nocheck
import { planMemberGroup } from './pivotMemberGroups.js';
import { canRebuildPivotRows } from '../spreadsheet/pivotGroupEditor.js';
import { captureXlsxPivotSource, planNativeXlsxPivot } from './pivotTool.js';
import { findPivotDateFields, planPivotDateGrouping, pivotDateUnits, pivotDateValue } from './pivotDates.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';

const displays=new Set(['normal','percentOfTotal','percentOfRow','percentOfCol','difference','percent','percentDiff','runTotal','index']);
const totalOptions=['auto','none','sum','countA','avg','max','min','product','count','stdDev','stdDevP','var','varP'];
export function reportSettings(table) {
  const row=table.fields[table.rowAxis.fields[0]],measure=table.dataFields[0],page=table.pageFields[0];
  return {rowGrandTotals:table.rowGrandTotals,columnGrandTotals:table.columnGrandTotals,
    showDrill:table.showDrill,showHeaders:table.showHeaders,repeatLabels:row.repeatLabels,layout:table.layout?.mode??'tabular',style:table.style,caption:row.name??'',
    summary:row.defaultSubtotal?'auto':row.subtotals[0]??'none',summaryTop:row.subtotalTop,
    showAll:row.showAll,insertBlankRow:row.insertBlankRow,insertPageBreak:row.insertPageBreak,
    showDataAs:measure.showDataAs,baseField:measure.baseField,baseItem:measure.baseItem,numberFormatId:measure.numberFormatId??0,
    filter:page?.field??null,selected:page?.selected??null};
}
function validateSettings(edit,fields,selectors,original) {
  const {style,filter,caption,layout,showDataAs,numberFormatId,summary}=edit;
  if (!['compact','outline','tabular'].includes(layout)||!displays.has(showDataAs)||!totalOptions.includes(summary)||
    typeof caption!=='string'||caption.length>255||!Number.isInteger(numberFormatId)||numberFormatId<0||numberFormatId>65535||
    style?.name && !/^PivotStyle(?:Light|Medium|Dark)[1-9]\d?$/u.test(style.name) && style.name!==original.style?.name)
    throw new Error('请检查透视表布局、标题、显示方式或格式。');
  if(filter!==null&&(!Number.isInteger(filter)||!fields[filter]||[selectors.rowField,selectors.columnField,selectors.valueField].includes(filter)))
    throw new Error('报表筛选字段不能和行、列或值字段重复。');
  if (['difference','percent','percentDiff','runTotal'].includes(showDataAs)&&
    (!Number.isInteger(edit.baseField)||![selectors.rowField,selectors.columnField].includes(edit.baseField)))
    throw new Error('请选择当前行或列中的基准字段。');
}
const totals=new Set(['sum','average','count','countNums','max','min']);
const scalar=value=>value===null||value===undefined ? {kind:'blank'}
  : typeof value==='number' ? {kind:'number',value}
    : typeof value==='boolean' ? {kind:'boolean',value}
      : typeof value==='string' ? {kind:'text',value} : value;
const bounds=reference=>parseXlsxCellRangeReference(reference);
const intersect=(a,b)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;

function findReport(ast,request) {
  const sheet=ast.worksheets.get(request.sheetId);
  const catalog=ast.workbook.advancedData;
  if(!sheet||sheet.opaqueSource) return {error:'Pivot worksheet is not available'};
  const position=typeof request.cell==='string'?parseXlsxCellReference(request.cell):undefined;
  const table=catalog?.pivotTables.find(item=>{
    if(item.sourcePart!==sheet.partPath) return false;
    if(request.pivotId!==undefined) return item.id===request.pivotId;
    const area=position&&item.location&&bounds(item.location.reference);
    return area && position.row>=area.start.row && position.row<=area.end.row
      && position.column>=area.start.column&&position.column<=area.end.column;
  });
  if(!table) return {error:'Select a PivotTable on the current worksheet'};
  const cache=catalog.pivotCacheDefinitions.find(item=>item.cacheId===table.cacheId&&(!table.cachePartPath||table.cachePartPath===item.partPath));
  return {table,cache,catalog};
}

function locate(ast,request,scope) {
  const report=findReport(ast,request);
  if(report.error) return report;
  const {table,cache,catalog}=report;
  const source=cache&&[...ast.worksheets.values()].find(item=>item.name===cache.source.sheetName&&!item.opaqueSource);
  if(!cache||!source||cache.source.kind!=='worksheet'||!cache.source.reference||!cache.records
      ||cache.calculatedItems.length||(!scope&&cache.extensionCacheId!==undefined)
      ||scope&&scope.cachePart!==cache.partPath
      ||cache.fields.some(field=>field.formula||!field.databaseField))
    return {error:'This pivot cache needs an unsupported connection or calculated field'};
  const grouped=cache.fields.filter(field=>field.group);
  const first=grouped[0];
  if(scope&&first||grouped.length>1||first&&(first.group.base!==first.index||first.group.parent!==undefined
      ||!pivotDateUnits.has(first.group.range?.kind)&&first.group.range?.kind!=='range'&&!first.group.members.length))
    return {error:'This pivot cache uses an unsupported native grouping layout'};
  let grouping=null;
  if(first){
    const g=first.group;
    if(g.members.length){
      const index=g.members.find(i=>g.members.indexOf(i)!==g.members.lastIndexOf(i));
      if(index===undefined)return {error:'无法识别离散分组成员。'};
      grouping={field:first.index,unit:'selection',name:g.items[index],members:first.sharedItems.filter((_,i)=>g.members[i]===index).map(String)};
    }else grouping={field:first.index,unit:g.range.kind,...(g.range.kind==='range'?{start:g.range.start,end:g.range.end,interval:g.range.interval}:{})};
  }
  const dateFields=findPivotDateFields(source,bounds(cache.source.reference),cache.fields);
  const related=catalog.pivotTables.filter(item=>item.cacheId===cache.cacheId&&(!item.cachePartPath||item.cachePartPath===cache.partPath)
    &&(!scope||scope.pivots.has(item.id)));
  const reports=[];
  for(const view of related){
    const destination=[...ast.worksheets.values()].find(item=>item.partPath===view.sourcePart&&!item.opaqueSource);
    const measure=view.dataFields[0];
    const authorship=catalog?.pivotLinks;
    const chart=authorship?.charts.some(link=>link.worksheetPivot&&link.name?.toLowerCase()===view.name.toLowerCase());
    const interactive=[...(authorship?.slicers??[]),...(authorship?.timelines??[])]
      .some(link=>link.partPath!==scope?.controlPart&&!scope?.controls?.some(c=>c.partPath===link.partPath)&&link.references.some(reference=>reference.name.toLowerCase()===view.name.toLowerCase()));
    if(!destination||destination.protection?.sheet||!view.location||view.rowAxis.fields.length!==1||view.columnAxis.fields.length>1
        ||view.pageFields.length>1||view.dataFields.length!==1||!totals.has(measure?.subtotal)||!displays.has(measure.showDataAs)
        ||scope&&![...view.rowAxis.fields,...view.columnAxis.fields].includes(scope.field)
        ||view.fields.some(field=>field.items.some(item=>item.detailsHidden||item.hidden&&field.index!==scope?.field
          &&!scope?.axisSelections?.has(field.index)))
        ||view.chartFormats?.length||chart||interactive) return {error:'This workbook has a linked or advanced PivotTable layout'};
    reports.push({table:view,destination,measure});
  }
  if(!reports.length||scope&&reports.length!==scope.pivots.size) return {error:'The control references unavailable PivotTables'};
  return {table,cache,source,reports,dateFields,grouping};
}

export function readXlsxPivotRevision(ast,request) {
  const info=locate(ast,request);
  if(info.error) return {error:info.error};
  const {table,cache,reports,dateFields,grouping}=info;
  const measure=table.dataFields[0];
  return {id:table.id,name:table.name,range:table.location.reference,cacheId:cache.cacheId,cachePart:cache.partPath,
    presentation:reportSettings(table),
    fields:cache.fields.map(({index,name,sharedItems})=>{
      const items=sharedItems.length?sharedItems:[...new Set(cache.records.rows.map(row=>row[index]))]
        .sort((a,b)=>String(a).localeCompare(String(b),'und',{numeric:true}));
      return {index,name,items:items.map(item=>String(item??'(空白)'))};
    }),rows:table.rowAxis.fields[0],columns:table.columnAxis.fields[0]??null,
    values:measure.field,subtotal:measure.subtotal,records:cache.records.count,dependentReports:reports.map(report=>report.table.name),
    dateFields,grouping};
}

function fieldFilterContext(ast,request) {
  const report=findReport(ast,request);
  if(report.error) return report;
  const {table,cache}=report;
  if(!cache) return {error:'This PivotTable cache is unavailable'};
  const axes=[...table.rowAxis.fields,...table.columnAxis.fields].filter(index=>index>=0);
  const chart=report.catalog.pivotLinks?.charts.some(link=>link.worksheetPivot && link.name.toLowerCase()===table.name.toLowerCase());
  const hierarchy=(chart || table.rowAxis.fields.length>1 || table.rowAxis.fields.some(index=>cache.fields[index]?.group))
    && canRebuildPivotRows(table,cache);
  const fields=axes.map(index=>{
    const field=cache.fields[index];
    return hierarchy && field?.group ? {...field,sharedItems:field.group.items} : field;
  });
  if(!fields.length||fields.some(field=>!field?.sharedItems.length))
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
  const timeline=cache.timelineData && fields.length===1 && report.catalog.pivotLinks?.timelines.find(link=>
    link.singleRange && link.bounds && link.views.length && link.extensionCacheId===cache.extensionCacheId
      && link.field===fields[0].name && link.references.some(ref=>ref.name.toLowerCase()===table.name.toLowerCase()));
  if(timeline?.selection) {
    const {start,end}=timeline.selection;
    axisSelections.set(axes[0],new Set(fields[0].sharedItems.flatMap((item,index)=>{
      const day=String(item).slice(0,10);
      return day>=start.slice(0,10) && day<=end.slice(0,10) ? [index] : [];
    })));
  }
  const scope={cachePart:cache.partPath,pivots:new Set([table.id]),field:axes[0],axisSelections,hierarchy,controls,timeline,
    controlPart:timeline?.partPath??controls[0]?.partPath};
  if (ast.worksheets.get(request.sheetId).protection?.sheet) return {error:'This PivotTable is protected'};
  const checked=hierarchy ? {} : locate(ast,request,scope);
  return checked.error ? checked : {table,fields,scope};
}

export function readXlsxPivotFieldFilter(ast,request) {
  const context=fieldFilterContext(ast,request);
  if(context.error) return {error:context.error};
  const {table,fields,scope}=context;
  return {id:table.id,name:table.name,fields:fields.map(field=>({
    index:field.index,name:table.fields[field.index]?.name??field.name,contiguousDates:Boolean(scope.timeline),
    items:field.sharedItems.map((item,index)=>({index,selected:scope.axisSelections.get(field.index).has(index),
      label:item==null?null:item.kind==='error'?item.code:String(item)})),
  }))};
}

export function planXlsxPivotFieldFilter(ast,command) {
  const context=fieldFilterContext(ast,command);
  if(context.error) throw new Error(context.error);
  const {fields,scope}=context;
  if(!Array.isArray(command.filters)||!command.filters.length||command.filters.length>fields.length)
    throw new Error('Select a PivotTable field to filter');
  const seen=new Set();
  let changed=false;
  for(const selection of command.filters){
    const {field:index,items}=selection??{};
    const field=fields.find(item=>item.index===index);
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
    const days=field.sharedItems.map(item=>String(item).slice(0,10));
    const chosen=days.filter((_,index)=>selected.has(index)).sort();
    const start=chosen[0],end=chosen.at(-1);
    if(days.some((day,index)=>!selected.has(index)&&day>=start&&day<=end))
      throw new Error('请选择连续的时间线日期范围。');
    return {timeline:{sheetId:ast.workbook.sheets.find(sheet=>sheet.partPath===view.sheetPart)?.id,
      cachePart:control.partPath,name:view.name,start,end}};
  }
  const controls=scope.controls.filter(control=>fields.some(field=>seen.has(field.index)
    &&field.name.toLowerCase()===control.field.toLowerCase()));
  return {table:context.table,scope,fields,controls,
    plan:scope.hierarchy ? undefined : planXlsxPivotRevision(ast,command,scope)};
}

export function planXlsxPivotRevision(ast,command,scope) {
  const context=locate(ast,command,scope);
  if(context.error) throw new Error(context.error);
  const {table,cache,source,reports,dateFields,grouping:currentGroup}=context;
  const refresh=command.kind==='sheet.refreshPivotCache';
  const fromCache=() => ({
    source, range:bounds(cache.source.reference), headers:cache.fields.map(field=>field.name),
    records:cache.records.rows.map(row=>row.map((value,index)=>{
      const field=cache.fields[index];
      const item=field?.sharedItems.findIndex(item=>item===value);
      return item>=0&&field.sharedItemTypes?.[item]==='d'?{kind:'date',value}:scalar(value);
    })),
  });
  let reference=cache.source.reference;
  if(command.sourceRange!==undefined){
    if(!refresh||scope||typeof command.sourceRange!=='string'||cache.source.definedName)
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
  const custom=['selection','range'].includes(settings?.unit);
  if(custom&&!table.rowAxis.fields.includes(settings.field))throw Error('请先选择行标签。');
  if(settings&&!custom&&(!dateFields.includes(settings.field)||!pivotDateUnits.has(settings.unit)))
    throw new Error('Select a date field with valid calendar entries');
  const dated=new Set(cache.fields.flatMap(field=>field.sharedItemTypes?.includes('d')?[field.index]:[]));
  if(settings&&!custom)dated.add(settings.field);
  const dateSystem=ast.workbook.properties.dateSystem??'1900';
  for(const row of data.records) for(const index of dated) row[index]=pivotDateValue(row[index],dateSystem);
  const grouping=custom?planMemberGroup(settings,data.records):settings&&planPivotDateGrouping(settings.field,settings.unit,data.records);
  const cacheIndex=(field,value)=>{
    const raw=value.kind==='error'?value:value.kind==='blank'?null:value.value;
    const index=cache.fields[field].sharedItems.findIndex(item=>Object.is(item,raw)||
      item?.kind==='error'&&raw?.kind==='error'&&item.code===raw.code);
    if(index<0) throw new Error('The stored PivotTable axis member is unavailable in its shared cache');
    return index;
  };
  const axisSelections=scope?.axisSelections;
  const filters=axisSelections&&[...axisSelections].filter(([field,items])=>items.size!==cache.fields[field].sharedItems.length);
  const include=filters ? row=>filters.every(([field,items])=>items.has(cacheIndex(field,row[field]))) : scope?.includes;
  const narrowed=include ? {...data,records:data.records.filter(include)} : data;
  const isolated=!!(refresh&&command.isolate&&command.sourceRange&&reference!==cache.source.reference&&reports.length>1);
  const plans=reports.filter(report=>!isolated||report.table.id===table.id).map(report=>{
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
    if(grouping?.field===selectors.valueField) throw new Error('A grouped date field can be used on a row or column axis');
    const original=reportSettings(pivot);
    const presentation={...original,...(changed?command.presentation:undefined)};
    if (changed && selectors.rowField!==pivot.rowAxis.fields[0] && presentation.caption===original.caption) presentation.caption='';
    if (changed && command.presentation)validateSettings(presentation,cache.fields,selectors,original);
    const request={...selectors,sheetId:report.destination.id,destination};
    const page=presentation.filter;
    const pageIndex=presentation.selected;
    const config={table:pivot,data:narrowed,allRows:data.records,grouping,presentation,scope:scope&&{field:scope.field,cacheIndex,axisSelections,
      cacheSize:field=>cache.fields[field].sharedItems.length}};
    const all=page!==null?planNativeXlsxPivot(ast,request,{...config,data,presentation:undefined,scope:undefined}):undefined;
    if (all) {
      const items=scope?cache.fields[page].sharedItems.map(scalar):all.definition.shared[page];
      const selected=pageIndex===null?undefined:items[pageIndex];
      if (pageIndex!==null && (!Number.isInteger(pageIndex)||!selected))throw new Error('请选择有效的报表筛选项。');
      if (selected) {
        config.data={...narrowed,records:narrowed.records.filter(row=>row[page]?.kind===selected.kind && Object.is(row[page].value,selected.value))};
        if(!config.data.records.length) throw new Error('该筛选组合没有匹配记录。');
      }
      if(!scope&&!grouping)config.scope={
        cacheIndex:(field,value)=>all.definition.shared[field].findIndex(v=>v.kind===value.kind&&Object.is(v.value,value.value)),
        cacheSize:field=>all.definition.shared[field].length,
        axisSelections:new Map([selectors.rowField,selectors.columnField].filter(i=>i!==null)
          .map(i=>[i,new Set(all.definition.shared[i].map((_,k)=>k))])),
      };
    }
    const reportView=planNativeXlsxPivot(ast,request,config);
    if(all)Object.assign(reportView.definition,{shared:all.definition.shared,records:all.definition.records});
    if(reportView.blockers.length||reportView.collisions.length) throw new Error([
      ...reportView.blockers, ...reportView.collisions.slice(0,20).map(cell=>'Occupied pivot destination '+cell),
    ].join(' · '));
    const writes=reportView.rows.flatMap(row=>row.fields);
    const occupied=new Set(writes.map(cell=>cell.cell));
    if (page!==null || pivot.pageFields.length) {
      const {row,column}=previous.start;
      if(row<2)throw new Error('报表上方没有放置筛选字段的空间。');
      const cells=[0,1].map(i=>formatXlsxCellReference({row:row-1,column:column+i}));
      if (!pivot.pageFields.length && (report.destination.cells.some(item=>cells.includes(item.reference)&&(item.content||item.formula)) ||
        [...(report.destination.tables??[]),...(report.destination.mergedRanges??[])].some(item=>intersect(bounds(item.range??item.reference),bounds(cells.join(':'))))))
        throw new Error('报表筛选位置已有数据，请先腾出报表上方一行。');
      const chosen=page===null?null:all.definition.shared[page][pageIndex];
      const labels=page===null?[]:[data.headers[page],pageIndex===null?'(全部)':String(chosen?.value??'(空白)')];
      for(const [i,cell] of cells.entries())writes.push({cell,content:labels.length?
        {kind:'inlineString',value:{kind:'plain',text:labels[i]}}:{kind:'blank'}});
    }
    for(let row=previous.start.row;row<=previous.end.row;row++) for(let column=previous.start.column;column<=previous.end.column;column++){
      const cell=formatXlsxCellReference({row,column});
      if(!occupied.has(cell)) writes.push({cell,content:{kind:'blank'}});
      if(writes.length>100_000) throw new RangeError('The pivot output is too large for one update');
    }
    return {...reportView.definition,presentation,writePresentation:changed,table:pivot,writes,range:bounds(reportView.destination)};
  });
  for(const [index,plan] of plans.entries()){
    if(plans.slice(0,index).some(other=>other.sheetId===plan.sheetId&&intersect(other.range,plan.range)))
      throw new Error('Updated PivotTables would overlap');
  }
  const newCacheId=isolated?Math.max(0,...ast.workbook.advancedData.pivotCacheDefinitions.map(c=>c.cacheId??0))+1:undefined;
  return {cache,plans,newCacheId,preserveCache:Boolean(scope)};
}
