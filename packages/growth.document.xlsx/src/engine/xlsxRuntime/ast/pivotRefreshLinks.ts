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
import { itemAt } from '@mokrew/contracts/field-values';
// A cache refresh updates *all* its consumers, but applies each control only
// to the reports identified by its sheet ID and name.
type Ref={sheetId:number;name:string};
type Link={partPath:string;field:string;extensionCacheId?:number;references:readonly Ref[];
  kind?:string;items?:readonly {selected:boolean;index:number}[];
  bounds?:{start:string;end:string};selection?:{start:string;end:string}};
type Report={id:string;name:string;sourcePart:string;cacheId:number;cachePartPath?:string};
type Cache={partPath:string;extensionCacheId?:number;cacheId?:number;fields:readonly {index:number;name:string;sharedItems:readonly unknown[]}[]};
import type {PivotValue as Item} from '../spreadsheet/gridEdits.js';
type Update={control:Link;field:number;reports:Set<string>;selection?:Set<number>;ordinals?:number[];bounds?:{start:string;end:string}};
const same=(a:string,b:string)=>a.toLowerCase()===b.toLowerCase();

export function linkedRefresh(cache:Cache|undefined,catalog:{pivotTables:readonly Report[];
  pivotLinks?:{slicers:readonly Link[];timelines:readonly Link[]}},sheets:readonly {partPath:string;sheetId:number}[]){
  if(cache?.extensionCacheId===undefined)return;
  const controls=[...catalog.pivotLinks?.slicers??[],...catalog.pivotLinks?.timelines??[]]
    .filter(link=>link.extensionCacheId===cache.extensionCacheId);
  if(!controls.length)return;
  const tables=catalog.pivotTables.filter(t=>t.cacheId===cache.cacheId&&(!t.cachePartPath||t.cachePartPath===cache.partPath));
  const updates:Update[]=controls.map(control=>{
    const field=cache.fields.find(f=>same(f.name,control.field));
    const reports=new Set<string>();
    for(const ref of control.references){
      const part=sheets.find(sheet=>sheet.sheetId===ref.sheetId)?.partPath;
      const target=tables.find(t=>t.sourcePart===part&&same(t.name,ref.name));
      if(!target)throw new Error('数据透视表连接已变化，无法安全刷新。');
      reports.add(target.id);
    }
    if(!field||!reports.size||(!control.bounds&&(!control.items?.length||control.kind!=='tabular')))
      throw new Error('无法定位透视筛选字段，已取消刷新。');
    return {control,field:field.index,reports};
  });
  return {refresh:true as const,controls,cachePart:cache.partPath,pivots:new Set(tables.map(t=>t.id)),updates};
}

// Slicer ordinals and date ranges are independent of the report sort order.
// Rebind by typed values before writing either the control or its consumers.
export function refreshSelections(updates:Update[],oldItems:Item[][],members:Item[][],key:(value:Item)=>string){
  const axes=new Map<string,Map<number,Set<number>>>();
  for(const update of updates){
    const {field,control}=update;
    const items=itemAt(members, field);
    const selection=new Set<number>();
    if(control.bounds){
      const dates=items.filter(item=>item.kind==='date').map(item=>String(item.value)).sort();
      if(!dates.length||dates.length!==items.length)throw new Error('时间线来源含空白或无效日期，已取消刷新。');
      const range=control.selection;
      update.bounds={start:itemAt(dates, 0),end:itemAt(dates, dates.length-1)};
      if(range&&(range.start.slice(0,10)<update.bounds.start.slice(0,10)||range.end.slice(0,10)>update.bounds.end.slice(0,10)))
        throw new Error('时间线选择超出了新的数据范围，请先清除筛选。');
      for(const [index,item] of items.entries()){
        if(item.kind!=='date') throw new Error('时间线来源含空白或无效日期，已取消刷新。');
        const day=item.value.slice(0,10);
        if(!range||day>=range.start.slice(0,10)&&day<=range.end.slice(0,10))selection.add(index);
      }
    }else{
      const old=itemAt(oldItems, field);
      const choices=control.items??[];
      if(choices.length!==old.length||new Set(choices.map(i=>i.index)).size!==old.length||
          choices.some(i=>!old[i.index]))throw new Error('切片器成员与缓存不一致，已取消刷新。');
      const selected=new Set(choices.filter(i=>i.selected).map(i=>key(itemAt(old, i.index))));
      const all=selected.size===old.length;
      const ordinals=new Map(old.map((item,index)=>[key(item),index]));
      update.ordinals=items.map(item=>ordinals.get(key(item))??-1);
      for(const [index,item] of items.entries())if(all||selected.has(key(item)))selection.add(index);
    }
    if(!selection.size)throw new Error('筛选的透视成员已不存在，请先清除筛选再刷新。');
    update.selection=selection;
    for(const report of update.reports){
      const entry=axes.get(report)??new Map<number,Set<number>>();
      if(entry.has(field))throw new Error('同一透视字段关联多个筛选控件，无法安全刷新。');
      entry.set(field,selection);
      axes.set(report,entry);
    }
  }
  return axes;
}
