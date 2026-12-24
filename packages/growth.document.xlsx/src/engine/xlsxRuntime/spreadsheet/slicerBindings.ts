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
import type { PivotExtensions } from './pivotWorkbookExtensions.js';
import type { XmlElement as Element } from './xmlMappedFields.js';
import { pivotControlDrawings, pivotControlRefs } from './pivotControlHosts.js';
import { XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE as x14, XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE as x15 } from './worksheetExtension.js';

const prefix='http://schemas.microsoft.com/office/2007/relationships/';
const roles = new Map([[prefix+'slicerCache','slicerCacheDefinition'],[prefix+'slicer','slicers']]);
const mime = new Map([['application/vnd.ms-excel.slicercache+xml','slicerCacheDefinition'],
  ['application/vnd.ms-excel.slicer+xml','slicers']]);
type Link={id:string;type:string;targetMode:string;resolvedTarget:string};
type Graph={contentTypes:OoxmlContentTypesModel;relationshipSets:readonly {sourcePart:string;relationships:readonly Link[]}[]};
type Inspection={profile:{spreadsheetml:string;relationshipAttributes:string;documentRelationships:string};
  parts:{workbook:string;sheets:readonly {partPath:string;kind:string;relationshipId:string}[]}};
type Catalog={
  pivotCacheDefinitions:readonly {partPath:string;extensionCacheId?:number;cacheId?:number;timelineData?:boolean;slicerData?:boolean;source:{kind:string}}[];
  pivotTables:readonly {name:string;partPath:string;sourcePart:string;cacheId:number}[];
};
const nodes=(e:Element|undefined,key:string,namespace=e?.name.namespaceUri):Element[] =>
  e?childOoxmlElements(e,namespace,key) as Element[]:[];
const attr=(e:Element|undefined,key:string,ns='') => getOoxmlAttribute(e,ns,key) as string|undefined;
const folded=(name:string)=>name.toLocaleLowerCase('und');
function invalid(path:string,why:string):never {throw new Error('XLSX slicer '+path+': '+why)}
function required(path:string,e:Element,key:string) {
  return attr(e,key) || invalid(path,'missing '+e.name.localName+'@'+key);
}
function uint(path:string,e:Element,key:string,fallback?:number) {
  const raw=attr(e,key)?.trim();
  if (raw===undefined && fallback!==undefined) return fallback;
  return raw && /^\+?\d+$/u.test(raw) && Number(raw)<=0xffffffff ? Number(raw) : invalid(path,'invalid '+key);
}
function flag(path:string,e:Element,key:string){
  const value=attr(e,key)?.trim()??'0';
  if (!['0','1','true','false'].includes(value)) invalid(path,'invalid '+key);
  return value==='true'||value==='1';
}
function list(path:string,e:Element,key:string) {
  const items=nodes(e,key);
  if (!items.length || items.length!==uint(path,e,'count',items.length)) invalid(path,'invalid '+key+' count');
  return items;
}
function unique(path:string,node:Element,key:string):Element;
function unique(path:string,node:Element,key:string,optional:boolean):Element|undefined;
function unique(path:string,e:Element,key:string,optional=false) {
  const values=nodes(e,key);
  if (values.length>1 || !optional&&!values.length) invalid(path,'expected one '+key);
  return values[0];
}
function validateOlap(path:string,olap:Element) {
  const levels=list(path,unique(path,olap,'levels'),'level');
  const member=(e:Element)=>{
    required(path,e,'n');
    for(const p of nodes(e,'p')) required(path,p,'n');
  };
  for (const level of levels) {
    const count=uint(path,level,'count');
    required(path,level,'uniqueName');
    const starts=new Set<number>();
    for (const range of nodes(unique(path,level,'ranges',true),'range')) {
      const start=uint(path,range,'startItem'), items=nodes(range,'i');
      if(start%1000!==0 || starts.has(start) || !items.length || items.length>1000 || start+items.length>count)
        invalid(path,'invalid OLAP page');
      starts.add(start);
      for (const item of items) {member(item);flag(path,item,'nd')}
    }
  }
  for(const selected of list(path,unique(path,olap,'selections'),'selection')) member(selected);
  return levels.length;
}


function extension(path:string,part:Element,ns:string,name:string,uri:string) {
  const list=unique(path,part,'extLst',true);
  const groups=[...nodes(list,'ext',ns),...nodes(list,'ext',x14)];
  const found=groups.flatMap(ext=>nodes(ext,name,x15).map(element=>({ext,element})));
  const entry=found[0];
  if(found.length>1 || found.length!==findOoxmlElements(part,x15,name).length ||
     (entry && (attr(entry.ext,'uri')?.toUpperCase()!==uri ||
      childOoxmlElements(entry.ext,undefined,undefined).length!==1)))
    invalid(path,'invalid or misplaced '+name);
  return entry?.element;
}
function childList(path:string,node:Element,key:string,uri:string){
  const items=nodes(node,key,uri);
  if(items.length!==childOoxmlElements(node,undefined,undefined).length)invalid(path,'unexpected child of '+node.name.localName);
  return items;
}
function validateHidden(path:string,node:Element,olap:Element|undefined) {
  const children=childList(path,node,'slicerCacheOlapLevelName',x15);
  const levels=nodes(nodes(olap,'levels')[0],'level');
  const seen=new Set<string>();
  if(children.length!==uint(path,node,'count',0))invalid(path,'invalid hidden level count');
  for(const entry of children) {
    const key=required(path,entry,'uniqueName');
    const matching=levels.filter(level=>attr(level,'uniqueName')===key);
    if(key.length>32767 || matching.length!==1 || seen.has(key))invalid(path,'invalid hidden level '+key);
    seen.add(key);
    const level=itemAt(matching, 0),hidden=uint(path,entry,'count');
    const observed=nodes(nodes(level,'ranges')[0],'range').flatMap(item=>nodes(item,'i'));
    const missing=observed.filter(item=>flag(path,item,'nd')).length;
    // OLAP ranges can be sparse. Uncached members can contribute to the
    // hidden count, so only the known lower and upper bounds are provable.
    if(hidden<missing || hidden>uint(path,level,'count')-(observed.length-missing))invalid(path,'inconsistent hidden count for '+key);
  }
}
function workbookConsumers(path:string,node:Element,connection:number|undefined,features:PivotExtensions){
  const refs=childList(path,node,'pivotTable',x14);
  if(!connection || !refs.length)invalid(path,'workbook reports need an OLAP slicer cache');
  const seen=new Set<string>();
  let settings:string|undefined;
  for(const ref of refs){
    uint(path,ref,'tabId'); // syntactically required, explicitly ignored for workbook reports
    const key=required(path,ref,'name').toUpperCase();
    const report=features.reports.get(key);
    if(!report||report.createdVersion<3||report.connection!==connection||seen.has(key))
      invalid(path,'invalid non-worksheet slicer consumer '+key);
    const flags=String(report.showCalcMbrs)+'/'+report.calculatedMembersInFilters;
    if(settings!==undefined&&settings!==flags)invalid(path,'inconsistent calculated members flags');
    settings=flags;
    seen.add(key);
  }
}

// MS-XLSX §§2.1.4–5. Resolve the OPC targets first, then the name-based
// links between their payloads. A view and its drawing share one sheet.
// Validation is only performed on save so a damaged source stays inspectable.
export function validateXlsxSlicerBindings(entries:ReadonlyMap<string,Uint8Array>,graph:Graph,
    inspection:Inspection,catalog:Catalog,tables:ReadonlyMap<string,{owner:string}>,features:PivotExtensions) {
  const {parts,profile}=inspection;
  const workbook=parts.workbook;
  const worksheets=parts.sheets.filter(s=>s.kind==='worksheet');
  const registered=new Map<string,string>();
  for (const path of entries.keys()) {
    const kind=mime.get(ooxmlContentTypeForPart(graph.contentTypes,path)?.toLowerCase()??'');
    if(kind) registered.set(path,kind);
  }
  const root=(path:string) => (inspectXlsxPartTree(entries,path).children.find((n:{kind:string})=>n.kind==='element') as Element|undefined) ?? invalid(path,'empty part');
  const rels=new Map(graph.relationshipSets.map(set=>[set.sourcePart,set.relationships]));
  const declared=new Set<string>();
  for(const [owner,links] of rels) for(const link of links) {
    if (registered.has(owner) && (registered.has(link.resolvedTarget) || link.type.startsWith('http://schemas.microsoft.com/office/')))
      invalid(owner,'forbidden outgoing relationship '+link.id);
    const kind=roles.get(link.type);
    if(!kind) continue;
    if (kind==='slicerCacheDefinition' ? owner!==workbook : !worksheets.some(sheet=>sheet.partPath===owner))
      invalid(owner,'wrong owner for '+link.id);
    if(link.targetMode!=='Internal' || registered.get(link.resolvedTarget)!==kind || declared.has(link.resolvedTarget))
      invalid(owner,'wrong or shared target for '+link.id);
    declared.add(link.resolvedTarget);
  }
  const main=root(workbook);
  const declarations=(source:Element,path:string,group:string,key:string,uri:string) => {
    const seen=new Set<string>();
    return nodes(nodes(source,'extLst')[0],'ext').flatMap(ext=>{
      const groups=[...nodes(ext,group,x14),...nodes(ext,group,x15)];
      return groups.flatMap(node=>{
        const ns=node.name.namespaceUri;
        // §2.4.47 permits a separate x15 cache list for table slicers.
        if((ns===x14 || group==='slicerList') && attr(ext,'uri')?.toUpperCase()!==uri)
          invalid(path,'wrong extension URI for '+group);
        if(seen.has(ns))invalid(path,'repeated '+group);
        seen.add(ns);
        return pivotControlRefs(node,key,x14,profile.relationshipAttributes,path,'slicer');
      });
    });
  };
  const refs=declarations(main,workbook,'slicerCaches','slicerCache','{BBE1A952-AA13-448E-AADC-164F8A28A991}');
  if (!registered.size&&!refs.length&&!features.olapCaches.size) return;
  if (registered.size!==declared.size) invalid(workbook,'unreferenced part');
  const payload=(owner:string,ref:Element,kind:string) => {
    const id=attr(ref,'id',profile.relationshipAttributes);
    const path=rels.get(owner)?.find(link=>link.id===id&&roles.get(link.type)===kind)?.resolvedTarget;
    if (!path || !declared.delete(path)) return invalid(owner,'missing or repeated reference '+id);
    const part=root(path);
    if (part.name.namespaceUri!==x14 || part.name.localName!==kind) invalid(path,'invalid root');
    return {part,path};
  };
  const sheets=new Map(nodes(nodes(main,'sheets')[0],'sheet').map(sheet=>[
    uint(workbook,sheet,'sheetId'),worksheets.find(s=>s.relationshipId===attr(sheet,'id',profile.relationshipAttributes))?.partPath]));
  const caches=new Map<string,number>();
  const allLevels=new Set<string>();
  const cacheIds=controlIdentifiers(invalid),viewIds=controlIdentifiers(invalid);
  const unboundOlap=new Set(features.olapCaches.keys());
  for (const ref of refs) {
    const {part,path}=payload(workbook,ref,'slicerCacheDefinition');
    cacheIds(path,part);
    const name=folded(required(path,part,'name')), field=required(path,part,'sourceName');
    if(caches.has(name))invalid(path,'duplicate cache name');
    const data=unique(path,part,'data',true);
    const tabular=nodes(data,'tabular'),olap=nodes(data,'olap');
    const ext=(name:string,uri:string)=>extension(path,part,profile.spreadsheetml,name,uri);
    const table=ext('tableSlicerCache','{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}');
    const hide=ext('slicerCacheHideItemsWithNoData','{470722E0-AACD-4C17-9CDC-17EF765DBC7E}');
    const consumers=ext('slicerCachePivotTables','{03082B11-2C62-411C-B77F-237D8FCFBE4C}');
    if(hide)validateHidden(path,hide,olap[0]);
    if(tabular.length+olap.length+Number(!!table)!==1) invalid(path,'expected one data source');
    if(table) {
      if(data||consumers||nodes(part,'pivotTables').length)invalid(path,'mixed table and pivot data sources');
      const id=uint(path,table,'tableId'),column=uint(path,table,'column');
      const sources=[...tables.keys()].map(root).filter(e=>Number(attr(e,'id'))===id);
      const columns=nodes(nodes(sources[0],'tableColumns')[0],'tableColumn').filter(c=>Number(attr(c,'id'))===column);
      if(sources.length!==1 || columns.length!==1 || attr(columns[0],'name')!==field)
        invalid(path,'invalid source table or column');
      if(!['ascending','descending'].includes(attr(table,'sortOrder')??'ascending'))invalid(path,'invalid table sortOrder');
      if(!['none','showItemsWithDataAtTop','showItemsWithNoData'].includes(attr(table,'crossFilter')??'showItemsWithDataAtTop'))
        invalid(path,'invalid table crossFilter');
      flag(path,table,'customListSort');
      if(childList(path,table,'extLst',x15).length>1)invalid(path,'duplicate table extLst');
      caches.set(name,0);
      continue;
    }
    const id=uint(path,tabular[0]??itemAt(olap,0),'pivotCacheId');
    const sources=catalog.pivotCacheDefinitions.filter(c=>!c.timelineData&&c.extensionCacheId===id);
    if(!id||sources.length!==1)invalid(path,'invalid pivotCacheId '+id);
    const cache=itemAt(sources, 0), definition=root(cache.partPath);
    if(consumers)workbookConsumers(path,consumers,olap.length?features.olapCaches.get(id):undefined,features);
    if(olap.length){
      if(cache.source.kind==='external'&&!cache.slicerData)invalid(cache.partPath,'OLAP slicer cache requires slicerData');
      unboundOlap.delete(id);
    }
    if (tabular[0]) {
      const fields=nodes(nodes(definition,'cacheFields')[0],'cacheField').filter(e=>attr(e,'name')===field);
      if(fields.length!==1||flag(path,itemAt(fields, 0),'serverField'))invalid(path,'invalid sourceName '+field);
      const source=itemAt(fields, 0);
      const shared=nodes(source,'sharedItems')[0];
      const group=nodes(nodes(source,'fieldGroup')[0],'groupItems')[0];
      const count=(group??shared)?.children.filter(n=>n.kind==='element'&&n.name.namespaceUri===definition.name.namespaceUri
        &&['b','d','e','m','n','s'].includes(n.name.localName)).length??0;
      const seen = new Set<number>();
      const items=unique(path,tabular[0],'items',true);
      for(const item of items?list(path,items,'i'):[]) {
        const index=uint(path,item,'x');
        if(index>=count||seen.has(index))invalid(path,'invalid member index '+index);
        seen.add(index);
        flag(path,item,'s');flag(path,item,'nd');
      }
      caches.set(name,0);
    } else {
      const hierarchies=nodes(nodes(definition,'cacheHierarchies')[0],'cacheHierarchy');
      const matches=hierarchies.filter(e=>attr(e,'uniqueName')===field);
      if (matches.length!==1 || ['measure','set','measures'].some(k=>flag(path,itemAt(matches, 0),k)))
        invalid(path,'invalid OLAP source hierarchy');
      if(attr(matches[0],'allUniqueName'))allLevels.add(name);
      caches.set(name,validateOlap(path,itemAt(olap, 0)));
    }
    const owners=new Set<string>();
    const group=unique(path,part,'pivotTables',true);
    if(group&&!nodes(group,'pivotTable').length)invalid(path,'empty pivotTables');
    for (const report of nodes(group,'pivotTable')) {
      const target=sheets.get(uint(path,report,'tabId'));
      const title=folded(required(path,report,'name'));
      const pivot=catalog.pivotTables.find(p=>p.sourcePart===target && folded(p.name)===title);
      if(!pivot || owners.has(pivot.partPath) || tabular.length&&pivot.cacheId!==cache.cacheId)
        invalid(path,'invalid connected PivotTable '+title);
      owners.add(pivot.partPath);
    }
  }
  if(unboundOlap.size)invalid(workbook,'unconsumed OLAP slicer cache');
  const names=new Set<string>();
  for (const {partPath:owner} of worksheets) {
    const sheet=root(owner);
    const ids=declarations(sheet,owner,'slicerList','slicer','{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}');
    if(ids.length>1)invalid(owner,'repeated view part');
    const drawingId=attr(nodes(sheet,'drawing')[0],'id',profile.relationshipAttributes);
    const drawing=rels.get(owner)?.find(link=>link.id===drawingId&&link.type===profile.documentRelationships+'/drawing')?.resolvedTarget;
    const shapes=drawing?pivotControlDrawings(root(drawing),drawing).filter(d=>d.kind==='slicer').map(d=>d.element):[];
    const shapeNames=new Set(shapes.map(shape=>folded(required(drawing??owner,shape,'name'))));
    if(shapeNames.size!==shapes.length) invalid(owner,'duplicate drawing name');
    for(const ref of ids) {
      const {part,path}=payload(owner,ref,'slicers');
      const views=nodes(part,'slicer');
      if(!views.length) invalid(path,'empty slicer view part');
      for(const view of views) {
        viewIds(path,view);
        const name=folded(required(path,view,'name')), key=folded(required(path,view,'cache'));
        if (names.has(name)||name.length>32767)invalid(path,'duplicate or invalid view name');
        names.add(name);
        if(!shapeNames.delete(name))invalid(path,'view has no matching drawing on its sheet');
        const levels=caches.get(key);
        if(levels===undefined)invalid(path,'missing view cache '+key);
        const level=uint(path,view,'level',0);
        if (levels ? level>=levels || level===0&&allLevels.has(key) : attr(view,'level')!==undefined)invalid(path,'invalid view level');
        const columns=uint(path,view,'columnCount',1);
        if(!columns||columns>20000||attr(view,'caption')==='')invalid(path,'invalid view columns or caption');
        uint(path,view,'startItem',0);uint(path,view,'rowHeight');
        flag(path,view,'lockedPosition');flag(path,view,'showCaption');
      }
    }
    if (shapeNames.size)invalid(owner,'drawing without a slicer view');
  }
  if (declared.size) invalid(workbook,'unused slicer relationship '+declared.values().next().value);
}
