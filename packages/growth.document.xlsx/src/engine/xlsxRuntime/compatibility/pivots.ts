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
import type {XlsxPivotMetadata} from '../ast/pivotMetadataView.js';

export type PivotWorkbook={
  sheets?:readonly {id:string;sheetId?:number;partPath?:string}[];
  advancedData?:XlsxPivotMetadata;
};

// Some spreadsheet applications dropped timeline parts in both round trips.
// Reports reached only via x15:timelineCachePivotCaches may also disappear.
// An ordinary slicer by itself survived the same edit sequence.
export function* pivotRisks(workbook:PivotWorkbook,onlySheet?:string,signal?:AbortSignal){
  const {advancedData:catalog,sheets=[]}=workbook;
  const links=catalog?.pivotLinks;
  const timelines=links?.timelines??[];
  const caches=catalog?.pivotCacheDefinitions?.filter(cache=>cache.timelineData)??[];
  if(!timelines.length&&!caches.length)return;
  const byPart=new Map(sheets.map(sheet=>[sheet.partPath,sheet]));
  const reports=catalog?.pivotTables??[];
  const same=(a:string,b:string)=>a.toLowerCase()===b.toLowerCase();
  const references=(table:typeof reports[number],list:readonly {sheetId:number;name:string}[])=>
    list.some(ref=>ref.sheetId===byPart.get(table.sourcePart)?.sheetId&&same(table.name,ref.name));
  const controls=[...timelines,...caches.filter(cache=>!timelines.some(t=>t.extensionCacheId!==undefined&&
    t.extensionCacheId===cache.extensionCacheId)).map(cache=>({cache,references:[],views:[],field:''}))];
  for(const control of controls){
    signal?.throwIfAborted();
    const owners='cache' in control?[control.cache]:caches.filter(cache=>control.extensionCacheId!==undefined&&
      cache.extensionCacheId===control.extensionCacheId);
    const targets=reports.filter(table=>references(table,control.references)||owners.some(c=>c.cacheId===table.cacheId&&
      (!table.cachePartPath||table.cachePartPath===c.partPath)));
    const views=control.views.map(view=>view.sheetPart);
    const anchor=targets.find(t=>onlySheet?byPart.get(t.sourcePart)?.id===onlySheet:views.includes(t.sourcePart))??
      (onlySheet?undefined:targets[0]);
    const location=byPart.get(anchor?.sourcePart??views.find(part=>!onlySheet||byPart.get(part)?.id===onlySheet));
    if(onlySheet&&location?.id!==onlySheet)continue;
    const sheetId=location?.id??sheets[0]?.id??'';
    const slicers=links?.slicers.filter(link=>targets.some(t=>references(t,link.references)))??[];
    const charts=links?.charts.filter(link=>link.worksheetPivot&&!link.externalPath&&targets.some(t=>
      link.sheetPart===t.sourcePart&&same(link.name,t.name)))??[];
    yield {sheetId,cell:anchor?.location?.reference.split(':')[0]??'',kind:'pivotTimeline' as const,
      field:control.field,cacheIds:owners.map(c=>c.cacheId),
      reports:targets.map(t=>({id:t.id,name:t.name,connected:references(t,control.references)})),
      slicers:slicers.map(s=>s.partPath),charts:charts.map(c=>c.chartPart),
      issues:[{risk:'pivot-loss',reason:'timeline-cache',severity:'critical'}]};
  }
}
