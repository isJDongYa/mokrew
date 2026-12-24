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
import type { OoxmlContentTypesModel } from '@mokrew/document/opc/ooxml/index';
import { controlIdentifiers } from './revisionIdentifiers.js';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { childOoxmlElements, getOoxmlAttribute, findOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import type { XmlElement as Element } from './xmlMappedFields.js';
import { pivotControlDrawings, pivotControlRefs } from './pivotControlHosts.js';
import { timelineDate, timelineInstant, timelineSourceKey } from './timelineDate.js';
import { XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE as x15 } from './worksheetExtension.js';

const prefix='http://schemas.microsoft.com/office/2010/relationships/';
const roles=new Map([[prefix+'TimelineCache','timelineCacheDefinition'],[prefix+'Timeline','timelines']]);
const types=new Map([['application/vnd.ms-excel.timelinecache+xml','timelineCacheDefinition'],
  ['application/vnd.ms-excel.timeline+xml','timelines']]);

type Link={id:string;type:string;targetMode:string;resolvedTarget:string};
type Graph={contentTypes:OoxmlContentTypesModel;relationshipSets:readonly {sourcePart:string;relationships:readonly Link[]}[]};
type Inspection={profile:{spreadsheetml:string;relationshipAttributes:string;documentRelationships:string};
  parts:{workbook:string;sheets:readonly {partPath:string;kind:string;relationshipId:string}[]}};
type Cache={partPath:string;cacheId?:number;timelineData?:boolean;extensionCacheId?:number;source:{kind:string}};
type Catalog={pivotCacheDefinitions:readonly Cache[];pivotTables:readonly {name:string;sourcePart:string;partPath:string;cacheId:number}[]};
const attr=(e:Element|undefined,name:string,uri='')=>getOoxmlAttribute(e,uri,name) as string|undefined;
const children=(node:Element|undefined,key:string,uri=x15)=>node?childOoxmlElements(node,uri,key) as Element[]:[];
const fold=(value:string|undefined)=>value?.toUpperCase()??'';
function invalid(path:string,message:string):never{throw new Error('XLSX timeline '+path+': '+message)}
function required(path:string,node:Element,key:string){return attr(node,key)||invalid(path,'missing '+node.name.localName+'@'+key)}
function uint(path:string,node:Element,key:string,max=0xffffffff){
  const value=required(path,node,key).trim();
  if(!/^\+?\d+$/u.test(value)||Number(value)>max)invalid(path,'invalid '+key);
  return Number(value);
}
function flag(path:string,node:Element,key:string){
  const value=attr(node,key);
  if(value!==undefined&&!['0','1','false','true'].includes(value.trim()))invalid(path,'invalid '+key);
}
function unique(path:string,node:Element,key:string):Element;
function unique(path:string,node:Element,key:string,optional:boolean):Element|undefined;
function unique(path:string,node:Element,key:string,optional=false) {
  const matches=children(node,key);
  if(matches.length>1||!optional&&!matches.length)invalid(path,'expected one '+key);
  return matches[0];
}
function dateRange(path:string,node:Element){
  const value=(key:string)=>timelineDate(attr(node,key))??invalid(path,'invalid '+node.name.localName+'@'+key);
  const start=timelineInstant(value('startDate')),end=timelineInstant(value('endDate'));
  if(start>end)invalid(path,'reversed '+node.name.localName);
  return {start,end};
}
const levels=new Set(['years','quarters','months','days','hours','minutes','seconds']);
const filterTypes=new Set(('unknown count percent sum captionEqual captionNotEqual captionBeginsWith captionNotBeginsWith '+
  'captionEndsWith captionNotEndsWith captionContains captionNotContains captionGreaterThan captionGreaterThanOrEqual '+
  'captionLessThan captionLessThanOrEqual captionBetween captionNotBetween valueEqual valueNotEqual valueGreaterThan '+
  'valueGreaterThanOrEqual valueLessThan valueLessThanOrEqual valueBetween valueNotBetween dateEqual dateNotEqual dateOlderThan '+
  'dateOlderThanOrEqual dateNewerThan dateNewerThanOrEqual dateBetween dateNotBetween tomorrow today yesterday nextWeek '+
  'thisWeek lastWeek nextMonth thisMonth lastMonth nextQuarter thisQuarter lastQuarter nextYear thisYear lastYear yearToDate '+
  'Q1 Q2 Q3 Q4 M1 M2 M3 M4 M5 M6 M7 M8 M9 M10 M11 M12').split(' '));

// MS-XLSX 2.1.7–8, 2.3.5 and 2.6.98–118. Unlike a slicer, a native
// timeline normally reads a date cache distinct from the report's cache.
export function validateXlsxTimelineBindings(entries:ReadonlyMap<string,Uint8Array>,graph:Graph,
    inspection:Inspection,catalog:Catalog,timelineOnly:ReadonlySet<string>){
  const {profile,parts}=inspection;
  const {workbook}=parts,ns=profile.spreadsheetml,r=profile.relationshipAttributes;
  const worksheets=parts.sheets.filter(s=>s.kind==='worksheet');
  const standard=(node:Element|undefined,key:string)=>children(node,key,ns);
  const xml=(path:string)=>(inspectXlsxPartTree(entries,path).children.find((n:{kind:string})=>n.kind==='element') as Element|undefined)
    ??invalid(path,'empty part');
  const root=xml(workbook);
  const registered=new Map<string,string>();
  for(const path of entries.keys()){
    const kind=types.get(ooxmlContentTypeForPart(graph.contentTypes,path)?.toLowerCase()??'');
    if(kind)registered.set(path,kind);
  }
  const rels=new Map(graph.relationshipSets.map(set=>[set.sourcePart,set.relationships]));
  const targets=new Set<string>();
  for(const [owner,links]of rels)for(const link of links){
    if(registered.has(owner)&&(registered.has(link.resolvedTarget)||link.type.startsWith('http://schemas.microsoft.com/office/')))
      invalid(owner,'outgoing relationship '+link.id);
    const kind=roles.get(link.type);
    if(!kind)continue;
    if(kind==='timelines'?!worksheets.some(sheet=>sheet.partPath===owner):owner!==workbook)invalid(owner,'invalid relationship owner '+link.id);
    if(link.targetMode!=='Internal'||registered.get(link.resolvedTarget)!==kind||targets.has(link.resolvedTarget))
      invalid(owner,'bad or shared relationship target '+link.id);
    targets.add(link.resolvedTarget);
  }
  function extension(path:string,node:Element,name:string,uri:string){
    const groups=standard(standard(node,'extLst')[0],'ext').flatMap(ext=>{
      const items=children(ext,name);
      if(items.length&&fold(attr(ext,'uri'))!==uri)invalid(path,'wrong extension URI for '+name);
      return items;
    });
    if(groups.length>1)invalid(path,'repeated '+name);
    return groups[0];
  }
  function declarations(path:string,node:Element,name:string,uri:string){
    const group=extension(path,node,name,uri);
    if(!group)return [];
    const refs=pivotControlRefs(group,name.slice(0,-1),x15,r,path,'timeline');
    if(!refs.length||(name==='timelineRefs'&&refs.length!==1))invalid(path,'invalid '+name+' count');
    return refs;
  }
  const refs=declarations(workbook,root,'timelineCacheRefs','{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}');
  const declared=extension(workbook,root,'timelineCachePivotCaches','{A2CB5862-8E78-49C6-8D9D-AF26E26ADB89}');
  if(declared)pivotControlRefs(declared,'pivotCache',ns,r,workbook,'timeline');
  if(!registered.size&&!refs.length&&!timelineOnly.size)return;
  if(targets.size!==registered.size)invalid(workbook,'unreferenced Timeline part');
  const payload=(owner:string,node:Element,kind:string)=>{
    const id=attr(node,'id',r);
    const path=rels.get(owner)?.find(link=>link.id===id&&roles.get(link.type)===kind)?.resolvedTarget;
    if(!path||!targets.delete(path))return invalid(owner,'missing or repeated reference '+id);
    const part=xml(path);
    if(part.name.namespaceUri!==x15||part.name.localName!==kind)invalid(path,'invalid '+kind+' root');
    return {part,path};
  };
  const sheets=new Map(standard(standard(root,'sheets')[0],'sheet').map(s=>[uint(workbook,s,'sheetId'),
    worksheets.find(w=>w.relationshipId===attr(s,'id',r))?.partPath]));
  const names=standard(standard(root,'definedNames')[0],'definedName');
  const caches=new Set<string>(),cacheIds=controlIdentifiers(invalid),columns=new Set<string>();
  const pivotField=(cache:Cache,field:string)=>{
    const path=cache.partPath;
    const definition=xml(path);
    const marker=extension(path,definition,'timelinePivotCacheDefinition','{5DA0FC9A-693D-419C-AD59-312A39285967}');
    if(marker){
      if(childOoxmlElements(marker,undefined,undefined).length || marker.attributes.some(a=>!a.name.namespaceUri&&a.name.localName!=='timelineData'))
        invalid(path,'invalid timelinePivotCacheDefinition');
      flag(path,marker,'timelineData');
    }
    const fields=standard(standard(definition,'cacheFields')[0],'cacheField');
    const matches=fields.filter(item=>fold(attr(item,'name'))===field);
    if(matches.length!==1)return invalid(path,'invalid native date field '+field);
    const data=standard(matches[0],'sharedItems')[0];
    const dates=standard(data,'d');
    for(const item of dates)if(!timelineDate(attr(item,'v')))invalid(path,'invalid shared date');
    if(data&&data.children.some(item=>item.kind==='element'&&item.name.namespaceUri===ns&&
        !['d','m'].includes(item.name.localName)))invalid(path,'non-date item in timeline field');
    if(data&&!dates.length&&attr(data,'containsDate')!=='1'&&attr(data,'containsDate')!=='true')
      invalid(path,'missing date items');
    for(const candidate of fields){
      const group=standard(candidate,'fieldGroup')[0],range=standard(group,'rangePr')[0];
      if(!group||!range||Number(attr(group,'base'))!==fields.indexOf(itemAt(matches, 0)))continue;
      if(!levels.has(attr(range,'groupBy')??''))invalid(path,'invalid grouping level');
      for(const key of ['startDate','endDate'])if(attr(range,key)!==undefined&&!timelineDate(attr(range,key)))
        invalid(path,'invalid group '+key);
      if(attr(range,'startDate')&&attr(range,'endDate'))dateRange(path,range);
    }
  };

  for(const ref of refs){
    const {part,path}=payload(workbook,ref,'timelineCacheDefinition');
    const name=fold(required(path,part,'name')),field=fold(required(path,part,'sourceName'));
    cacheIds(path,part);
    if(caches.has(name))invalid(path,'duplicate timeline cache name');
    caches.add(name);
    const associated=names.filter(n=>fold(attr(n,'name'))===name&&attr(n,'localSheetId')===undefined);
    if(associated.length!==1||associated[0]?.children.map(n=>'value'in n?n.value:'').join('')!=='#N/A')
      invalid(path,'expected workbook defined name with #N/A');
    const state=unique(path,part,'state');
    for(const key of ['minimalRefreshVersion','lastRefreshVersion'])uint(path,state,key);
    flag(path,state,'singleRangeFilterState');
    const filter=required(path,state,'filterType');
    if(!filterTypes.has(filter))invalid(path,'invalid filterType');
    const dates=unique(path,state,'bounds');
    const bounds=dateRange(path,dates);
    const selected=unique(path,state,'selection',true);
    if(selected){
      if(state.children.indexOf(selected)>state.children.indexOf(dates))invalid(path,'selection must precede bounds');
      const selection=dateRange(path,selected);
      if(selection.start<bounds.start||selection.end>bounds.end)invalid(path,'selection outside bounds');
    }
    const extra=unique(path,part,'timelinePivotFilter',true);
    if(extra){
      if(part.children.indexOf(extra)<part.children.indexOf(state))invalid(path,'state must precede timelinePivotFilter');
      if(['dateEqual','dateBetween','unknown'].includes(filter))invalid(path,'forbidden timelinePivotFilter');
      uint(path,extra,'id');uint(path,extra,'fld');flag(path,extra,'useWholeDay');
    }
    const id=uint(path,state,'pivotCacheId');
    const sources=catalog.pivotCacheDefinitions.filter(item=>item.extensionCacheId===id);
    const source=sources[0];
    if(!source||sources.length!==1||!source.timelineData||!timelineOnly.has(source.partPath))
      return invalid(path,'invalid timeline pivotCacheId '+id);
    const sourceKey=timelineSourceKey(source.source);
    if(!sourceKey)return invalid(path,'unresolved source');
    if(source.source.kind==='worksheet')pivotField(source,field);
    const group=unique(path,part,'pivotTables',true);
    const consumers=children(group,'pivotTable');
    if(group&&part.children.indexOf(group)>part.children.indexOf(state))invalid(path,'pivotTables must precede state');
    if(group&&!consumers.length)invalid(path,'empty pivotTables');
    for(const item of consumers){
      const tabId=uint(path,item,'tabId'),title=fold(required(path,item,'name'));
      if(tabId===0xffffffff&&source.source.kind==='external')continue;
      const matches=catalog.pivotTables.filter(table=>table.sourcePart===sheets.get(tabId)&&fold(table.name)===title);
      const table=matches[0];
      if(matches.length!==1||!table)return invalid(path,'unresolved consumer '+tabId+' '+title);
      const key=JSON.stringify([table.partPath,sourceKey,field]);
      if(columns.has(key))invalid(path,'duplicate consumer for the same column');
      columns.add(key);
      if(uint(table.partPath,xml(table.partPath),'createdVersion')<3)invalid(path,'consumer createdVersion below 3');
      const cache=catalog.pivotCacheDefinitions.find(item=>item.cacheId===table.cacheId);
      if(!cache||sourceKey!==timelineSourceKey(cache.source))return invalid(path,'consumer source mismatch');
      // A pre-existing single-cache workbook is readable for compatibility.
      // readXlsxTimelineDrawing explicitly flags this case in the AST.
      if(source!==cache){
        if(cache.timelineData||timelineOnly.has(cache.partPath))invalid(path,'consumer uses a different timeline pivot cache');
        if(cache.source.kind==='worksheet')pivotField(cache,field);
      }
    }
  }
  const styles=new Set<string>();
  const style=rels.get(workbook)?.find(l=>l.type===profile.documentRelationships+'/styles'&&l.targetMode==='Internal');
  if(style)for(const item of findOoxmlElements(xml(style.resolvedTarget),x15,'timelineStyle') as Element[])
    styles.add(attr(item,'name')??'');
  const views=new Set<string>(),viewIds=controlIdentifiers(invalid);
  for(const {partPath:owner}of worksheets){
    const sheet=xml(owner);
    const refs=declarations(owner,sheet,'timelineRefs','{7E03D99C-DC04-49D9-9315-930204A7B6E9}');
    const drawingId=attr(standard(sheet,'drawing')[0],'id',r);
    const drawing=rels.get(owner)?.find(link=>link.id===drawingId&&link.type===profile.documentRelationships+'/drawing')?.resolvedTarget;
    const shapes=drawing?pivotControlDrawings(xml(drawing),drawing).filter(d=>d.kind==='timeline').map(d=>d.element):[];
    const linked=new Set<string>();
    for(const ref of refs){
      const {part,path}=payload(owner,ref,'timelines');
      const list=children(part,'timeline');
      if(!list.length)invalid(path,'empty timelines');
      for(const view of list){
        const name=fold(required(path,view,'name'));
        if(views.has(name)||name.length>32767)invalid(path,'invalid or repeated timeline view name');
        views.add(name);viewIds(path,view);
        if(!caches.has(fold(required(path,view,'cache'))))invalid(path,'unknown timeline cache');
        if(shapes.filter(shape=>fold(attr(shape,'name'))===name).length!==1)invalid(path,'missing or ambiguous timeline shape');
        linked.add(name);
        for(const key of ['level','selectionLevel'])uint(path,view,key,3);
        for(const key of ['showHeader','showSelectionLabel','showTimeLevel','showHorizontalScrollbar'])flag(path,view,key);
        if(attr(view,'caption')==='')invalid(path,'empty caption');
        const scroll=attr(view,'scrollPosition'),styleName=attr(view,'style');
        if(scroll!==undefined&&!timelineDate(scroll))invalid(path,'invalid scrollPosition');
        if(styleName!==undefined&&!/^TimelineStyle(?:Light|Dark)[1-6]$/u.test(styleName)&&!styles.has(styleName))
          invalid(path,'unknown timeline style');
      }
    }
    if(shapes.some(shape=>!linked.has(fold(attr(shape,'name')))))invalid(owner,'unbound timeline shape');
  }
  if(targets.size)invalid(workbook,'unreferenced timeline relationships');
}
