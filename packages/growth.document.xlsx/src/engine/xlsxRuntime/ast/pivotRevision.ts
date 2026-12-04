// @ts-nocheck
import { captureXlsxPivotSource, planNativeXlsxPivot } from './pivotTool.js';
import { findPivotDateFields, planPivotDateGrouping, pivotDateUnits, pivotDateValue } from './pivotDates.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from '../spreadsheet/cellReference.js';

const totals=new Set(['sum','average','count','countNums','max','min']);
const scalar=value=>value===null||value===undefined ? {kind:'blank'}
  : typeof value==='number' ? {kind:'number',value}
    : typeof value==='boolean' ? {kind:'boolean',value}
      : typeof value==='string' ? {kind:'text',value} : value;
const bounds=reference=>parseXlsxCellRangeReference(reference);
const intersect=(a,b)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;

function locate(ast,request,scope) {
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
  const source=cache&&[...ast.worksheets.values()].find(item=>item.name===cache.source.sheetName&&!item.opaqueSource);
  if(!cache||!source||cache.source.kind!=='worksheet'||!cache.source.reference||!cache.records
      ||cache.calculatedItems.length||(!scope&&cache.extensionCacheId!==undefined)
      ||scope&&scope.cachePart!==cache.partPath
      ||cache.fields.some(field=>field.formula||!field.databaseField))
    return {error:'This pivot cache needs an unsupported connection or calculated field'};
  const grouped=cache.fields.filter(field=>field.group);
  const first=grouped[0];
  if(scope&&first||grouped.length>1||first&&(first.group.base!==first.index||first.group.parent!==undefined
      ||!pivotDateUnits.has(first.group.range?.kind)||first.group.members.length))
    return {error:'This pivot cache uses an unsupported native grouping layout'};
  const grouping=first?{field:first.index,unit:first.group.range.kind}:null;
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
      .some(link=>link.partPath!==scope?.controlPart&&link.references.some(reference=>reference.name.toLowerCase()===view.name.toLowerCase()));
    if(!destination||destination.protection?.sheet||!view.location||view.rowAxis.fields.length!==1||view.columnAxis.fields.length>1
        ||view.pageFields.length||view.dataFields.length!==1||!totals.has(measure?.subtotal)||measure.showDataAs!=='normal'
        ||scope&&![...view.rowAxis.fields,...view.columnAxis.fields].includes(scope.field)
        ||view.fields.some(field=>field.items.some(item=>item.detailsHidden||item.hidden&&field.index!==scope?.field))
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
    fields:cache.fields.map(({index,name})=>({index,name})),rows:table.rowAxis.fields[0],columns:table.columnAxis.fields[0]??null,
    values:measure.field,subtotal:measure.subtotal,records:cache.records.count,dependentReports:reports.map(report=>report.table.name),
    dateFields,grouping};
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
  const data=refresh ? captureXlsxPivotSource(ast,{sourceSheetId:source.id,range:cache.source.reference}) : fromCache();
  if(JSON.stringify(data.headers)!==JSON.stringify(cache.fields.map(field=>field.name)))
    throw new Error('The current source header row does not match this shared cache');
  if(data.records.some(record=>record.length!==data.headers.length)) throw new Error('The pivot cache records no longer match the source fields');
  const settings=refresh||command.grouping===undefined?currentGroup:command.grouping;
  if(settings&&(!dateFields.includes(settings.field)||!pivotDateUnits.has(settings.unit)))
    throw new Error('Select a date field with valid calendar entries');
  const dated=new Set(cache.fields.flatMap(field=>field.sharedItemTypes?.includes('d')?[field.index]:[]));
  if(settings)dated.add(settings.field);
  const dateSystem=ast.workbook.properties.dateSystem??'1900';
  for(const row of data.records) for(const index of dated) row[index]=pivotDateValue(row[index],dateSystem);
  const grouping=settings&&planPivotDateGrouping(settings.field,settings.unit,data.records);
  const cacheIndex=(field,value)=>{
    const raw=value.kind==='error'?value:value.kind==='blank'?null:value.value;
    const index=cache.fields[field].sharedItems.findIndex(item=>Object.is(item,raw)||
      item?.kind==='error'&&raw?.kind==='error'&&item.code===raw.code);
    if(index<0) throw new Error('The stored PivotTable axis member is unavailable in its shared cache');
    return index;
  };
  const narrowed=scope?{...data,records:data.records.filter(scope.includes)}:data;
  const plans=reports.map(report=>{
    const pivot=report.table;
    const changed=!scope&&!refresh&&pivot.id===table.id;
    const previous=bounds(pivot.location.reference);
    const destination=formatXlsxCellReference(previous.start);
    const selectors={
      rowField:changed?command.rowField:pivot.rowAxis.fields[0],
      columnField:changed?command.columnField:pivot.columnAxis.fields[0]??null,
      valueField:changed?command.valueField:report.measure.field,
      subtotal:changed?command.subtotal:report.measure.subtotal,
    };
    if(grouping?.field===selectors.valueField) throw new Error('A grouped date field can be used on a row or column axis');
    const reportView=planNativeXlsxPivot(ast,{...selectors,sheetId:report.destination.id,destination},
      {table:pivot,data:narrowed,grouping,scope:scope&&{field:scope.field,cacheIndex,cacheSize:cache.fields[scope.field].sharedItems.length}});
    if(reportView.blockers.length||reportView.collisions.length) throw new Error([
      ...reportView.blockers, ...reportView.collisions.slice(0,20).map(cell=>'Occupied pivot destination '+cell),
    ].join(' · '));
    const writes=reportView.rows.flatMap(row=>row.fields);
    const occupied=new Set(writes.map(cell=>cell.cell));
    for(let row=previous.start.row;row<=previous.end.row;row++) for(let column=previous.start.column;column<=previous.end.column;column++){
      const cell=formatXlsxCellReference({row,column});
      if(!occupied.has(cell)) writes.push({cell,content:{kind:'blank'}});
      if(writes.length>100_000) throw new RangeError('The pivot output is too large for one update');
    }
    return {...reportView.definition,table:pivot,writes,range:bounds(reportView.destination)};
  });
  for(const [index,plan] of plans.entries()){
    if(plans.slice(0,index).some(other=>other.sheetId===plan.sheetId&&intersect(other.range,plan.range)))
      throw new Error('Updated PivotTables would overlap');
  }
  return {cache,plans,preserveCache:Boolean(scope)};
}
