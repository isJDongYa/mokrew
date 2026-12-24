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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { childOoxmlElements, getOoxmlAttribute, findOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectXlsxPartTree } from '../opc/partTrees.js';
import { decodeSpreadsheetText } from './spreadsheetText.js';
import { xmlDateTime } from './xmlDateTime.js';
import { XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE as x14, XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE as x15 } from './worksheetExtension.js';
import type { XmlElement as Element } from './xmlMappedFields.js';
import { cacheProperties } from './cacheTableExtensions.js';
import { pivotControlRefs } from './pivotControlHosts.js';

type Cache={partPath:string;cacheId?:number;extensionCacheId?:number;source:{kind:string;connectionId?:number}};
type Table={partPath:string;sourcePart:string;cacheId:number;relationshipId:string;name:string;location?:{reference:string}};
type Link={id:string;type:string;resolvedTarget:string;targetMode:string};
type Profile={spreadsheetml:string;relationshipAttributes:string;documentRelationships:string};
type Entries=ReadonlyMap<string,Uint8Array>;
const kids=(node:Element|undefined,name?:string,uri=node?.name.namespaceUri):Element[]=>
  node?childOoxmlElements(node,uri,name):[];
const elements=(node:Element):Element[]=>childOoxmlElements(node,undefined,undefined);
const attr=(node:Element|undefined,key:string,uri=''):string|undefined=>getOoxmlAttribute(node,uri,key);
function fail(path:string,message:string):never {throw new Error('XLSX pivot extension '+path+': '+message)}
const text=(node:Element|undefined)=>node?.children.map(v=>v.kind==='text'||v.kind==='cdata'?v.value:'').join('')??'';
function read(entries:Entries,path:string) {
  const root=inspectXlsxPartTree(entries,path).children.find(n=>n.kind==='element');
  if(!root)fail(path,'missing root');
  return root;
}
function uint(node:Element,key:string,path:string,max?:number):number;
function uint(node:Element,key:string,path?:string,max?:number):number|undefined;
function uint(node:Element,key:string,path?:string,max=0xffffffff) {
  const raw=attr(node,key)?.trim();
  if(raw && /^\+?\d+$/.test(raw) && Number(raw)<=max)return Number(raw);
  if(path!==undefined)fail(path,'invalid '+node.name.localName+'@'+key);
  return undefined;
}
function flag(node:Element|undefined,key:string,path?:string,fallback=false) {
  const value=attr(node,key)?.trim();
  if(value===undefined)return fallback;
  if(value==='1'||value==='true')return true;
  if(path && value!=='0' && value!=='false')fail(path,'invalid '+key);
  return false;
}
function payload(root:Element,uri:string,key:string,guid:string,path?:string) {
  const all=kids(kids(root,'extLst')[0],'ext');
  const matches=all.flatMap((ext,index)=>kids(ext,key,uri).map(node=>({ext,index,node})));
  const hit=matches[0];
  if(path && (matches.length>1 || matches.length!==findOoxmlElements(root,uri,key).length ||
    hit && (attr(hit.ext,'uri')?.toUpperCase()!==guid || elements(hit.ext).length!==1)))
    fail(path,'misplaced or repeated '+key);
  return hit;
}

// x14 and x15 use the same local name and different host GUIDs. Keep
// both separate from ordinary and timeline caches when assigning IDs.
export function workbookPivotGroups(root:Element,profile:Profile,path?:string) {
  function group(uri:string,key:string,guid:string,item:string,target:string){
    const list=payload(root,uri,key,guid,path)?.node;
    if(!list)return [];
    return path?pivotControlRefs(list,item,target,profile.relationshipAttributes,path,'pivot'):kids(list,item,target);
  }
  const reports=group(x15,'pivotTableReferences','{983426D0-5260-488C-9760-48F4B6AC55F4}','pivotTableReference',x15);
  if(path&&reports.length!==findOoxmlElements(root,x15,'pivotTableReference').length)
    fail(path,'misplaced pivotTableReference');
  return {
    olap:group(x14,'pivotCaches','{876F7934-8845-4945-9796-88D515C7AA90}','pivotCache',profile.spreadsheetml),
    external:group(x15,'pivotCaches','{841E416B-1EF1-43B6-AB56-02D37102CBD5}','pivotCache',profile.spreadsheetml),
    reports,
  };
}

export function pivotCacheFeatures(root:Element,path?:string) {
  const id=cacheProperties(root,path);
  const version=payload(root,x15,'pivotCacheIdVersion','{ABF5C744-AB39-4B91-8756-CFA1BBC848D5}',path);
  if(path && version && (!id || id.index>=version.index || !id.properties.extensionCacheId || elements(version.node).length))
    fail(path,'pivotCacheIdVersion must follow a nonzero pivotCacheId');
  return {
    ...id?.properties,
    ...(version && {cacheIdVersion:omitUndefined({
      supported:uint(version.node,'cacheIdSupportedVersion',path,255),
      created:uint(version.node,'cacheIdCreatedVersion',path,255),
    })}),
  };
}
function scalar(type:string,raw:string,path?:string) {
  if(type==='bl'&&!raw)return null;
  if(type==='str'&&raw.length<=65535)return raw;
  if(type==='n'&&/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(raw.trim())&&Number.isFinite(Number(raw)))return Number(raw);
  if(type==='b'&&(raw==='true'||raw==='false'))return raw==='true';
  if(type==='e'&&['#DIV/0!','#VALUE!','#NUM!','#N/A','#GETTING_DATA'].includes(raw))return {error:raw};
  if(type==='d'&&xmlDateTime(raw))return raw;
  if(path)fail(path,'invalid pivot value type or literal '+type);
  return undefined;
}
function sequence(parent:Element,key:string,path?:string) {
  const list=kids(parent,key);
  if(path && (!list.length || elements(parent).length!==list.length ||
    (key!=='pivotRow' && list.length!==uint(parent,'count',path))))fail(path,'invalid '+key+' count');
  return list;
}

// MS-XLSX §§2.6.133–137. A chart-only report has no sheet cells.
// Parse stored rows only, never allocate a rectangle from declared counts.
export function workbookReportValues(root:Element,path?:string) {
  const formats=payload(root,x15,'pivotTableServerFormats','{C510F80B-63DE-4267-81D5-13C33094786E}',path)?.node;
  const data=payload(root,x15,'pivotTableData','{44433962-1CF7-4059-B4EE-95C3D5FFCF73}',path)?.node;
  const serverFormats=formats?sequence(formats,'serverFormat',path).map(n=>{
    if(path && elements(n).length)fail(path,'invalid serverFormat');
    return {culture:attr(n,'culture'),format:attr(n,'format')};
  }):[];
  if(!data)return {serverFormats};
  const rowCount=uint(data,'rowCount',path), columnCount=uint(data,'columnCount',path);
  const cacheId=uint(data,'cacheId',path);
  const sourceRows=sequence(data,'pivotRow',path);
  if(path && (sourceRows.length!==rowCount || Number(attr(kids(root,'rowItems')[0],'count'))!==rowCount ||
      !columnCount || Number(attr(kids(root,'colItems')[0],'count'))!==columnCount))fail(path,'pivotTableData dimensions do not match report axes');
  const seenRows=new Set<number>();
  const rows=sourceRows.map((row,index)=>{
    const r=attr(row,'r')===undefined?index:uint(row,'r',path)??index;
    const cells=sequence(row,'c',path);
    if(path && (rowCount===undefined || r>=rowCount || seenRows.has(r) || cells.length!==columnCount))fail(path,'invalid pivot row index or width');
    seenRows.add(r);
    const seenCols=new Set<number>();
    return {index:r,cells:cells.map((cell,ordinal)=>{
      const i=attr(cell,'i')===undefined?ordinal:uint(cell,'i',path)??ordinal;
      const type=attr(cell,'t')??'n', value=kids(cell,'v')[0], extra=kids(cell,'x')[0];
      const list=elements(cell);
      if(path && (columnCount===undefined || i>=columnCount || seenCols.has(i) || !value || elements(value).length || list[0]!==value ||
        list.length!==(extra?2:1) || (extra && (list[1]!==extra || elements(extra).length))))
        fail(path,'invalid pivot column index or content');
      seenCols.add(i);
      const raw=decodeSpreadsheetText(text(value));
      const field={index:i,type,raw,value:scalar(type,raw,path)};
      if(!extra)return field;
      const formatIndex=attr(extra,'in')===undefined?undefined:uint(extra,'in',path);
      if(path && formatIndex!==undefined && formatIndex>=serverFormats.length)fail(path,'server format index out of range');
      const background=attr(extra,'bc'),foreground=attr(extra,'fc');
      if(path && [background,foreground].some(v=>v!==undefined&&!/^[\da-f]{8}$/i.test(v)))fail(path,'invalid server color');
      return {...field,style:{formatIndex,background,foreground,bold:flag(extra,'b',path),italic:flag(extra,'i',path),
        underline:flag(extra,'un',path),strike:flag(extra,'st',path)}};
    })};
  });
  return {serverFormats,pivotData:{cacheId,rowCount,columnCount,rows}};
}

type PivotReportExtension={connection:number;showCalcMbrs:boolean;calculatedMembersInFilters:boolean;createdVersion:number};
export type PivotExtensions={
  olapCaches:Map<number,number>;
  reports:Map<string,PivotReportExtension>;
};

export function validateWorkbookPivotGroups(entries:Entries,profile:Profile,workbook:string,links:readonly Link[],
    groups:ReturnType<typeof workbookPivotGroups>,caches:readonly Cache[],tables:readonly Table[],timelineOnly:ReadonlySet<string>):PivotExtensions & { olapConnections:ReadonlySet<number> } {
  const declarations=new Set<string>(),external=new Set<number>(),slicers=new Set<number>();
  const olapCaches:PivotExtensions['olapCaches']=new Map<number, number>(),reports:PivotExtensions['reports']=new Map<string,PivotReportExtension>();
  for(const ref of groups.reports) {
    const id=attr(ref,'id',profile.relationshipAttributes);
    if(!id)fail(workbook,'missing pivot table relationship');
    if(declarations.has(id))fail(workbook,'duplicate pivotTableReference '+id);
    declarations.add(id);
  }
  for(const ref of groups.olap)slicers.add(uint(ref,'cacheId',workbook));
  for(const ref of groups.external)external.add(uint(ref,'cacheId',workbook));
  const olapConnections=new Set<number>();
  if(external.size || slicers.size || caches.some(c=>c.source.kind==='external')) {
    const link=links.find(item=>item.type===profile.documentRelationships+'/connections'&&item.targetMode==='Internal');
    if(link)for(const node of kids(read(entries,link.resolvedTarget),'connection'))
      if(!flag(node,'deleted',link.resolvedTarget)&&kids(node,'olapPr').length===1)olapConnections.add(uint(node,'id',link.resolvedTarget));
  }
  const available=new Set<number>(),used=new Set<number>(),declaredExtensions=new Set<number>();
  const byId=new Map(caches.map(c=>[c.cacheId,c]));
  for(const cache of caches) {
    const {partPath:path,cacheId:id,extensionCacheId:extended,source}=cache;
    const root=read(entries,path);
    const hidden=id!==undefined&&external.has(id),slicer=id!==undefined&&slicers.has(id);
    const version=kidVersion(root);
    const feature=pivotCacheFeatures(root,path);
    if(extended!==undefined){
      if(declaredExtensions.has(extended))fail(path,'ambiguous extension cache ID '+extended);
      declaredExtensions.add(extended);
    }
    if(!hidden&&!slicer&&!version)continue;
    if(!extended)fail(path,'missing or ambiguous extension cache ID');
    if(version&&!hidden&&!timelineOnly.has(path))fail(path,'unbound pivotCacheIdVersion');
    if(!hidden&&!slicer)continue;
    if(source.kind!=='external'||!source.connectionId||!olapConnections.has(source.connectionId))
      fail(path,'extended pivot cache requires an OLAP connection');
    if(Boolean(feature.slicerData)!==slicer)fail(path,'slicerData disagrees with workbook cache group');
    if(slicer)olapCaches.set(extended,source.connectionId);
    if(hidden){
      if(!feature.cacheIdVersion)fail(path,'missing pivotCacheIdVersion');
      available.add(extended);
    }
  }
  const reportNames=new Map<string,number>();
  for(const table of tables) {
    const key=table.name.toUpperCase();
    reportNames.set(key,(reportNames.get(key)??0)+1);
  }
  for(const table of tables) {
    const {partPath:path,name}=table;
    const root=read(entries,path);
    if(table.sourcePart!==workbook) {
      if(external.has(table.cacheId)||slicers.has(table.cacheId))fail(path,'worksheet cannot use a private pivot cache');
      if(['pivotTableData','pivotTableServerFormats'].some(key=>findOoxmlElements(root,x15,key).length))
        fail(path,'workbook-only data on a worksheet PivotTable');
      continue;
    }
    if(!declarations.delete(table.relationshipId))fail(path,'missing pivotTableReference');
    if(!external.has(table.cacheId))fail(path,'non-worksheet report must use an x15 cache');
    if(!/^\$?A\$?1(?::|$)/i.test(table.location?.reference??''))fail(path,'non-worksheet location must begin at A1');
    const key=name.toUpperCase();
    if(reportNames.get(key)!==1)fail(path,'duplicate non-worksheet report name '+name);
    const extension=payload(root,x14,'pivotTableDefinition','{962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2}',path)?.node;
    if(flag(extension,'enableEdit',path)||['pivotEdits','pivotChanges','conditionalFormats'].some(k=>findOoxmlElements(root,x14,k).length))
      fail(path,'editing or conditional formats are forbidden on non-worksheet reports');
    const {pivotData}=workbookReportValues(root,path);
    const cache=byId.get(table.cacheId);
    if(!cache||cache.source.connectionId===undefined||cache.extensionCacheId===undefined)fail(path,'missing pivot report cache connection');
    if(!pivotData||pivotData.cacheId!==cache.extensionCacheId)fail(path,'pivotTableData.cacheId must match the extension cache ID');
    used.add(cache.extensionCacheId);
    reports.set(key,{connection:cache.source.connectionId,showCalcMbrs:flag(root,'showCalcMbrs',path,true),
      calculatedMembersInFilters:flag(extension,'calculatedMembersInFilters',path),
      createdVersion:attr(root,'createdVersion')===undefined?0:uint(root,'createdVersion',path,255)});
  }
  if(declarations.size)fail(workbook,'unresolved pivotTableReference');
  for(const id of available)if(!used.has(id))fail(workbook,'unconsumed x15 pivot cache '+id);
  return {olapCaches,reports,olapConnections};
}
function kidVersion(node:Element) {
  return kids(kids(node,'extLst')[0],'ext').some(ext=>kids(ext,'pivotCacheIdVersion',x15).length);
}
