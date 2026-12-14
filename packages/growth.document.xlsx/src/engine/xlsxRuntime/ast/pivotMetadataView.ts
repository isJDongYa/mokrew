import { reportSettings } from './pivotRevision.js';
import { canRebuildPivotRows } from '../spreadsheet/pivotGroupEditor.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import type { XlsxPivotChartLink, XlsxSlicerLink, XlsxTimelineLink } from '../spreadsheet/pivotLinkedParts.js';

type PivotField = { index: number; name?: string; formula?: string; caption?: string; group?: DocumentFields; sharedItems?: unknown[]; sharedItemTypes?:string[] };
type Cache = { cacheId?: number; partPath: string; recordCount?: number; records?:{rows?:readonly (readonly unknown[])[]}; source: DocumentFields;
  fields: PivotField[]; calculatedItems: DocumentFields[]; extensionCacheId?: number; timelineData?: boolean };
type Axis = { fields: number[]; items?: { kind: string; repeat: number; indexes: number[] }[] };
export type Pivot = { id: string; name: string; cacheId: number; sourcePart: string; cachePartPath?: string;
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
  return { ...view, cachePart:link.partPath, field: link.field, items,missingMode:link.missingMode,selectable };
}

export function readXlsxTimelineDrawing(catalog:XlsxPivotMetadata|undefined,sheetPart:string|undefined,name:unknown) {
  const matches=(catalog?.pivotLinks?.timelines??[]).flatMap(link=>link.views.filter(view=>
    view.sheetPart===sheetPart&&sameName(view.name,name)).map(view=>({link,view})));
  if(matches.length!==1)return;
  const {link,view}=matches[0]!;
  if(!link.bounds)return;
  const cache=declaredCache(catalog,link.extensionCacheId,true);
  const field=cache?.fields.find(item=>sameName(item.name,link.field));
  const references=!cache?[]:(catalog?.pivotTables??[]).filter(table=>usesCache(table,cache)
    &&link.references.some(reference=>sameName(table.name,reference.name)));
  const selectable=field?.sharedItemTypes?.includes('d')&&link.singleRange
    &&['unknown','dateEqual','dateBetween'].includes(link.filter??'unknown')&&references.length===link.references.length
    &&references.length>0&&references.every(table=>table.rowAxis?.fields.includes(field.index)||table.columnAxis?.fields.includes(field.index))
    &&!cache?.fields.some(item=>item.group||item.formula);
  return {...view,cachePart:link.partPath,field:link.field,selection:link.selection,bounds:link.bounds,selectable:Boolean(selectable)};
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
  const reason=!cache?.records?.rows?.length||cache.source.kind!=='worksheet'?'需要本地工作表和完整的缓存记录。':
    catalog?.pivotTables?.filter(t=>usesCache(t,cache)).length!==1||cache.extensionCacheId!==undefined?
      '请先分离共享缓存和切片器。':
    !table.location||!table.rowAxis?.items?.length||table.rowAxis.fields.length!==1||
      !table.columnAxis||table.columnAxis.fields.length>1||table.dataFields.length!==1||measure?.subtotal!=='sum'||
      measure.showDataAs!=='normal'||table.pageFields?.length||cache.fields.some(f=>f.group)||
      table.fields?.some(f=>f.items?.some(i=>i.hidden))?'需要单行字段、至多一个列字段、未筛选的求和透视表。':
    items.some(i=>i.field!==axis||!i.name||!i.formula)?'当前计算项的轴或作用区域不支持修改。':'';
  return {fields,items,reason,available:!reason};
}

export function xlsxPivotOutline(catalog: XlsxPivotMetadata | undefined, partPath: string | undefined) {
  if (!partPath) return [];
  return (catalog?.pivotTables ?? []).filter(table => table.sourcePart === partPath)
    .map(table=>{
      const cache=catalog?.pivotCacheDefinitions?.find(c=>usesCache(table,c));
      const row=table.rowAxis?.fields[0],column=table.columnAxis?.fields[0],measure=table.dataFields[0];
      const linked=catalog?.pivotLinks?.slicers.filter(link=>link.kind==='tabular'&&cache?.extensionCacheId!==undefined&&link.extensionCacheId===cache.extensionCacheId);
      return {id:table.id,name:table.name,reference:table.location?.reference,location:table.location,
        calculations:pivotCalculations(catalog,table,cache),
        grouped:cache?.fields.some(f=>!!f.group),
        rowLabels:row===undefined?undefined:table.rowAxis?.items?.map(item=>{
          const cacheIndex=table.fields?.[row]?.items?.[item.indexes[0]!]?.cacheIndex;
          return item.kind==='grand'||cacheIndex===undefined?null:cache?.fields[row]?.sharedItems?.[cacheIndex];
        }),
        names:cache?.fields.map(f=>f.name),source:cache?.source,cacheId:cache?.cacheId,
        hierarchy:table.rowAxis&&table.rowAxis.fields.length>1&&canRebuildPivotRows(table,cache)?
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
        connections:linked?.map(link=>({name:link.field,cachePart:link.partPath,refs:link.references.map(r=>r.name)})),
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
        : cache?.fields[field.field]?.sharedItems?.[field.selected] })),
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
