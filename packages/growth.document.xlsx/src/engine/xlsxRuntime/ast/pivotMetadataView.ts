import { timelineSourceKey } from '../spreadsheet/timelineDate.js';
import { reportSettings } from './pivotRevision.js';
import { canRebuildPivotRows } from '../spreadsheet/pivotGroupEditor.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import type { XlsxPivotChartLink, XlsxSlicerLink, XlsxTimelineLink } from '../spreadsheet/pivotLinkedParts.js';

type PivotField = { index: number; databaseField?: boolean; name?: string; formula?: string; caption?: string; group?: DocumentFields; sharedItems?: unknown[]; sharedItemTypes?:string[] };
type Cache = { dynamicSource?:import('../spreadsheet/pivotDynamicSource.js').PivotDynamicSource;cacheId?: number; partPath: string; recordCount?: number; records?:{rows?:readonly (readonly unknown[])[]}; source: DocumentFields;
  fields: PivotField[]; calculatedItems: DocumentFields[]; extensionCacheId?: number; timelineData?: boolean;
  relationshipId?:string; slicerData?:boolean; supportSubqueryNonVisual?:boolean; supportSubqueryCalcMem?:boolean;
  supportAddCalcMems?:boolean };
type Axis = { fields: number[]; items?: { kind: string; repeat: number; indexes: number[] }[] };
export type Pivot = { id: string; name: string; cacheId: number; sourcePart: string; partPath?: string; cachePartPath?: string;
  location?: { reference: string; firstDataRow?: number; firstDataColumn?: number };
  layout?: DocumentFields;
  rowAxis?: Axis;
  columnAxis?: Axis;
  fields?: { insertPageBreak?:boolean; items?: { cacheIndex?:number;hidden?: boolean; detailsHidden?: boolean }[] }[];
  showDrill?: boolean; showHeaders?:boolean;
  dataFields: (DocumentFields & { field: number; name: string })[];
  pageFields?: (DocumentFields & { field?: number })[];
  chartFormats?: { chart?: number; format?: number; series: boolean }[];
};
type Links = { charts: XlsxPivotChartLink[]; slicers: XlsxSlicerLink[]; timelines: XlsxTimelineLink[] };
export type XlsxPivotMetadata = { pivotTables?: Pivot[]; pivotCacheDefinitions?: Cache[]; pivotLinks?: Links };
type Sheet = { id: string; name: string; partPath?: string; state?: string; sheetId?: number };

function sameName(left: string | undefined, right: unknown) {
  return typeof right === 'string' && left?.toLowerCase() === right.toLowerCase();
}

function declaredCache(catalog: XlsxPivotMetadata | undefined, id: number | undefined, timeline: boolean) {
  if (id === undefined) return;
  const matching = (catalog?.pivotCacheDefinitions ?? []).filter(cache => cache.extensionCacheId === id && Boolean(cache.timelineData) === timeline);
  if (matching.length === 1) return matching[0];
}

function slicerItems(link: XlsxSlicerLink, cache: Cache | undefined) {
  const field = cache?.fields.find(field => sameName(field.name, link.field));
  return link.items.map(item => ({ ...item, value: field?.sharedItems?.[item.index] }));
}

export function readXlsxSlicerDrawing(catalog: XlsxPivotMetadata | undefined, sheetPart: string | undefined, name: unknown) {
  const matches = (catalog?.pivotLinks?.slicers ?? []).flatMap(link => link.views.filter(view =>
    view.sheetPart === sheetPart && sameName(view.name, name)).map(view => ({ link, view })));
  if (matches.length !== 1) return;
  const { link, view } = matches[0]!;
  const cache = declaredCache(catalog, link.extensionCacheId, false);
  if(cache && link.kind==='olap' && link.olap) {
    const level=link.olap.levels[view.level??0];
    if(!level)return;
    const selected=new Set(link.olap.selections.map(member=>member.name));
    const items=level.ranges.flatMap(range=>range.items.map((item,index)=>({
      index:(range.startItem??0)+index,value:item.caption??item.name,selected:selected.has(item.name),noData:item.noData,
    })));
    if(level.sortOrder!=='natural')items.sort((a,b)=>String(a.value).localeCompare(String(b.value),undefined,{numeric:true})
      *(level.sortOrder==='descending'?-1:1));
    if(level.crossFilter==='showItemsWithDataAtTop')items.sort((a,b)=>Number(a.noData)-Number(b.noData));
    return {...view,cachePart:link.partPath,field:link.field,items,missingMode:level.crossFilter,
      descending:level.sortOrder==='descending',selectable:false,
      connectedReports:[...link.references,...link.workbookReports??[]].map(report=>report.name)};
  }
  if (!cache || link.kind !== 'tabular') return;
  const field=cache.fields.find(item=>sameName(item.name,link.field));
  const references=(catalog?.pivotTables??[]).filter(table=>usesCache(table,cache)
    &&link.references.some(reference=>sameName(table.name,reference.name)));
  const selectable=field!==undefined&&references.length===link.references.length&&references.length>0
    &&references.every(table=>table.rowAxis?.fields.includes(field.index)||table.columnAxis?.fields.includes(field.index)
      ||table.rowAxis?.fields.length===1&&table.columnAxis&&table.columnAxis.fields.length<=1&&!!cache.records)
    &&(!cache.fields.some(item=>item.group||item.formula) || references.every(table=>canRebuildPivotRows(table,cache)));
  const items=slicerItems(link,cache);
  if(view.descending)items.sort((a,b)=>String(b.value).localeCompare(String(a.value),undefined,{numeric:true}));
  if(link.missingMode==='showItemsWithDataAtTop')items.sort((a,b)=>Number(a.noData)-Number(b.noData));
  return { ...view, cachePart:link.partPath, field: link.field, items,missingMode:link.missingMode,selectable,
    connectedReports:references.map(report=>report.name) };
}

export function readXlsxTimelineDrawing(catalog:XlsxPivotMetadata|undefined,sheetPart:string|undefined,name:unknown,sheets:readonly Sheet[]=[]) {
  const matches=(catalog?.pivotLinks?.timelines??[]).flatMap(link=>link.views.filter(view=>
    view.sheetPart===sheetPart&&sameName(view.name,name)).map(view=>({link,view})));
  if(matches.length!==1)return;
  const {link,view}=matches[0]!;
  if(!link.bounds)return;
  const cache=declaredCache(catalog,link.extensionCacheId,true);
  const field=cache?.fields.find(item=>sameName(item.name,link.field));
  const targets=link.references.map(ref=>{
    const owner=sheets.find(sheet=>sheet.sheetId===ref.sheetId);
    const report=catalog?.pivotTables?.find(table=>table.sourcePart===owner?.partPath&&sameName(table.name,ref.name));
    const data=catalog?.pivotCacheDefinitions?.find(entry=>report&&usesCache(report,entry));
    const date=data?.fields.find(item=>sameName(item.name,link.field));
    return {ref,report,data,date};
  });
  const shared=!!cache&&targets.some(t=>t.data===cache);
  const reportCache=targets[0]?.data;
  const selectable=field?.sharedItemTypes?.includes('d')&&link.singleRange&&!!reportCache?.source.reference&&
    ['unknown','dateEqual','dateBetween'].includes(link.filter??'unknown')&&
    timelineSourceKey(cache!.source)===timelineSourceKey(reportCache.source)&&
    targets.every(({report,data,date})=>report&&data===reportCache&&date?.sharedItemTypes?.includes('d')
      &&(report.rowAxis?.fields.includes(date.index)||report.columnAxis?.fields.includes(date.index)))
    &&!reportCache.fields.some(item=>item.group||item.formula);
  const consumers=targets.map(({ref,report,data,date})=>({...ref,reportPart:report?.partPath,cachePart:data?.partPath,
    fieldIndex:date?.index,groups:data?.fields.filter(item=>item.group?.base===date?.index&&item.group?.range)
      .map(item=>({field:item.name,range:item.group?.range}))}));
  return {...view,cachePart:link.partPath,cacheRelationshipId:link.relationshipId,pivotCachePart:cache?.partPath,
    extensionCacheId:link.extensionCacheId,field:link.field,fieldIndex:field?.index,consumers,filter:link.filter,
    minimalRefreshVersion:link.minimalRefreshVersion,lastRefreshVersion:link.lastRefreshVersion,
    singleRange:link.singleRange,selection:link.selection,bounds:link.bounds,selectable:Boolean(selectable),
    ...(shared&&{compatibility:'XLSX_TIMELINE_SHARED_REPORT_CACHE'})};
}

function relatedPivots(catalog: XlsxPivotMetadata | undefined, sheets: readonly Sheet[], source: Sheet, table: Pivot,
  fileTitle: string | undefined) {
  const places = (part: string) => sheets.find(sheet => sheet.partPath === part)?.name;
  const views = <T extends { sheetPart: string }>(values: T[]) => values.map(view => ({ ...view, sheetName: places(view.sheetPart) }));
  const forTable = (link: { references: { sheetId: number; name: string }[] }) =>
    link.references.some(reference => reference.sheetId === source.sheetId && sameName(reference.name, table.name));
  const targetNames = (references: XlsxSlicerLink['references']) => references.map(reference => ({
    ...reference, sheetName: sheets.find(sheet => sheet.sheetId === reference.sheetId)?.name,
  }));
  const links = catalog?.pivotLinks;
  const charts = (links?.charts ?? []).filter(chart => chart.worksheetPivot && !chart.externalPath
    && sameName(chart.name, table.name) && (!chart.sheet || sameName(chart.sheet, source.name))
    && (!chart.book || sameName(chart.book, fileTitle))).map(chart => ({
    ...chart, sheetName: places(chart.sheetPart), formats: chart.formatId === undefined ? []
      : table.chartFormats?.filter(format => format.chart === chart.formatId) ?? [],
  }));
  const slicers = (links?.slicers ?? []).filter(forTable).map(link => {
    const cache = declaredCache(catalog, link.extensionCacheId, false);
    return { ...link, references: targetNames(link.references), views: views(link.views), cacheId: cache?.cacheId,
      items: slicerItems(link, cache) };
  });
  const timelines = (links?.timelines ?? []).filter(forTable).map(link => ({
    ...link, references: targetNames(link.references), views: views(link.views),
    cacheId: declaredCache(catalog, link.extensionCacheId, true)?.cacheId,
  }));
  return { charts, slicers, timelines };
}

function startOf(reference: string | undefined) {
  return reference?.split(':', 1)[0];
}
function usesCache(table: Pivot, cache: Cache): boolean {
  return table.cacheId === cache.cacheId && (!table.cachePartPath || table.cachePartPath === cache.partPath);
}
export function pivotCalculations(catalog:XlsxPivotMetadata|undefined,table:Pivot,cache:Cache|undefined){
  const fields=cache?.fields.filter(f=>!!f.formula).map(f=>({name:f.name,formula:f.formula,index:f.index}))??[];
  const items=(cache?.calculatedItems??[]).map((item,index)=>{
    const area=item.area as {references?:{field?:number;members?:number[]}[]}|undefined;
    const ref=area?.references?.[0],member=ref?.members?.[0],field=Number(item.field??ref?.field);
    return {index,name:member===undefined?undefined:cache?.fields[field]?.sharedItems?.[member],
      member,field,formula:item.formula};
  });
  const axis=table.rowAxis?.fields[0],measure=table.dataFields[0];
  const shared=cache&&(catalog?.pivotTables?.filter(t=>usesCache(t,cache)).length??0)>1;
  const reason=!cache?.records?.rows?.length||cache.source.kind!=='worksheet'?'需要本地工作表和完整的缓存记录。':
    cache.extensionCacheId!==undefined?
      '请先分离共享缓存和切片器。':
    !table.location||!table.rowAxis?.items?.length||table.rowAxis.fields.length!==1||
      !table.columnAxis||table.columnAxis.fields.length>1||table.dataFields.length!==1||measure?.subtotal!=='sum'||
      measure.showDataAs!=='normal'||table.pageFields?.length||cache.fields.some(f=>f.group)||
      table.fields?.some(f=>f.items?.some(i=>i.hidden))?'需要单行字段、至多一个列字段、未筛选的求和透视表。':
    items.some(i=>i.field!==axis||!i.name||!i.formula)?'当前计算项的轴或作用区域不支持修改。':'';
  // An independent local cache can be created in the same AST transaction as
  // the first calculation. A linked control or computed source must stay shared.
  const canIsolate=!!shared&&!reason&&!items.length&&!fields.length&&!!cache?.source.reference&&
    !cache.source.definedName&&(!cache.dynamicSource||cache.dynamicSource.kind==='empty')&&
    ![...catalog?.pivotLinks?.slicers??[],...catalog?.pivotLinks?.timelines??[]]
      .some(control=>control.references.some(ref=>sameName(ref.name,table.name)));
  return {fields,items,reason:reason||(shared?'请先分离共享缓存和切片器。':''),available:!reason&&!shared,canIsolate};
}

export function xlsxPivotOutline(catalog: XlsxPivotMetadata | undefined, partPath: string | undefined) {
  if (!partPath) return [];
  return (catalog?.pivotTables ?? []).filter(table => table.sourcePart === partPath)
    .map(table=>{
      const cache=catalog?.pivotCacheDefinitions?.find(c=>usesCache(table,c));
      const row=table.rowAxis?.fields[0],column=table.columnAxis?.fields[0],measure=table.dataFields[0];
      const linked=catalog?.pivotLinks?.slicers.filter(link=>link.kind==='tabular'&&cache?.extensionCacheId!==undefined&&link.extensionCacheId===cache.extensionCacheId);
      return {id:table.id,name:table.name,reference:table.location?.reference,location:table.location,
        ...(cache?.source.kind==='external'&&table.pageFields?.length===1?{pageField:table.pageFields[0]?.field}:{}),
        calculations:pivotCalculations(catalog,table,cache),
        grouped:cache?.fields.some(f=>!!f.group),
        measureCount:table.dataFields.length,valueCaption:measure?.name,
        rowGrandIndex:table.rowAxis?.items?.findIndex(item=>item.kind==='grand'),
        columnGrandIndex:table.columnAxis?.items?.findIndex(item=>item.kind==='grand'),
        columnLabels:column===undefined?undefined:table.columnAxis?.items?.map(item=>{
          const key=table.fields?.[column]?.items?.[item.indexes[0]!]?.cacheIndex;
          return item.kind==='grand'||key===undefined?null:cache?.fields[column]?.sharedItems?.[key];
        }),
        rowLabels:row===undefined?undefined:table.rowAxis?.items?.map(item=>{
          const cacheIndex=table.fields?.[row]?.items?.[item.indexes[0]!]?.cacheIndex;
          return item.kind==='grand'||cacheIndex===undefined?null:cache?.fields[row]?.sharedItems?.[cacheIndex];
        }),
        names:cache?.fields.map(f=>f.name),source:cache?.source,cacheId:cache?.cacheId,
        hierarchy:table.rowAxis&&table.rowAxis.fields.length>1&&canRebuildPivotRows(table,cache!)?
          table.rowAxis.items?.map((item,index,rows)=>{
            const field=table.rowAxis!.fields[item.repeat],next=rows[index+1];
            if(field===undefined||item.repeat>=table.rowAxis!.fields.length-1||item.kind==='grand'||item.kind==='blank')return null;
            const member=table.fields?.[field]?.items?.[item.indexes[0]!];
            if(!member||member.hidden)return null;
            return {index,level:item.repeat,field,child:table.rowAxis!.fields[item.repeat+1],
              collapsed:member.detailsHidden??(item.kind==='default'&&(!next||next.repeat<=item.repeat||next.kind==='grand'))};
          }):undefined,
        rowIndexes:table.rowAxis?.fields,columnIndexes:table.columnAxis?.fields,rowField:row,columnField:column??null,
        valueField:measure?.field,subtotal:measure?.subtotal,showHeaders:table.showHeaders,showDrill:table.showDrill,
        filtered:table.fields?.some(f=>f.items?.some(i=>i.hidden)),
        connections:linked?.map(link=>({name:link.field,cachePart:link.partPath,refs:link.references.map(r=>r.name),
          filtered:link.items.some(i=>!i.selected)})),
        presentation:row!==undefined&&table.fields?.[row]&&measure?reportSettings(table):undefined};
    });
}

export function readXlsxPivotMetadata(catalog: XlsxPivotMetadata | undefined, sheets: readonly Sheet[], request: DocumentFields,
  fileTitle?: string) {
  const source = sheets.find(sheet => sheet.id === request.sheet);
  const cell = typeof request.cell === 'string' ? sheetAddress(request.cell) : undefined;
  if (!source?.partPath || !cell) return;
  const table = catalog?.pivotTables?.findLast(candidate => {
    const range = candidate.sourcePart === source.partPath && candidate.location && sheetRange(candidate.location.reference);
    return range && cell.row >= range.start.row && cell.row <= range.end.row
      && cell.column >= range.start.column && cell.column <= range.end.column;
  });
  if (!table) return;
  const cache = catalog?.pivotCacheDefinitions?.find(candidate => usesCache(table, candidate));
  const names = (indexes: readonly number[] = []) => indexes.map(index => index === -2 ? { field: index, name: 'Values' }
    : { field: index, name: cache?.fields[index]?.caption ?? cache?.fields[index]?.name ?? String(index) });
  const dependencies = !cache ? [] : (catalog?.pivotTables ?? []).filter(candidate => usesCache(candidate, cache)).map(candidate => {
    const owner = sheets.find(sheet => sheet.partPath === candidate.sourcePart);
    const hidden = owner?.state === 'hidden' || owner?.state === 'veryHidden';
    return { id: candidate.id, name: candidate.name, sheetName: owner?.name, sheet: hidden ? undefined : owner?.id,
      reference: candidate.location?.reference, cell: startOf(candidate.location?.reference), mode: candidate.layout?.mode };
  });
  return {
    id: table.id, name: table.name, range: table.location?.reference, layout: table.layout,
    rows: names(table.rowAxis?.fields), columns: names(table.columnAxis?.fields),
    measures: table.dataFields.map(field => ({ ...field, source: names([field.field])[0]?.name })),
    filters: (table.pageFields ?? []).map(field => ({ ...field, source: field.field === undefined ? undefined : names([field.field])[0]?.name,
      item: field.field === undefined || typeof field.selected !== 'number' ? undefined
        : cache?.fields[field.field]?.sharedItems?.[table.fields?.[field.field]?.items?.[field.selected]?.cacheIndex??field.selected] })),
    cache: cache && { id: cache.cacheId, partPath: cache.partPath, records: cache.recordCount, source: cache.source },
    calculatedFields: cache?.fields.filter(field => field.formula !== undefined).map(field => ({ name: field.name, formula: field.formula })) ?? [],
    calculatedItems: cache?.calculatedItems.map(item => ({ ...item, name: typeof item.field === 'number' ? names([item.field])[0]?.name : undefined })) ?? [],
    groups: cache?.fields.flatMap((field, index) => field.group ? [{
      ...(field.group as { items?: unknown[]; members?: number[]; base?: number }),
      name: names([index])[0]?.name,
      baseName: typeof field.group.base === 'number' ? names([field.group.base])[0]?.name : undefined,
    }] : []) ?? [],
    dependencies,
    ...relatedPivots(catalog, sheets, source, table, fileTitle),
  };
}
