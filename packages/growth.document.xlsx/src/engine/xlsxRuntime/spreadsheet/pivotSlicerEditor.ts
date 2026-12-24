import {requirePivot} from './pivotPlans.js';
import type { SpreadsheetEdit, SpreadsheetSnapshot, XlsxDefinedNameEdit, XlsxWorkbookSheetModel } from './spreadsheetTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode, OoxmlXmlText, XlsxNamespaceProfile } from '@mokrew/document/opc/ooxml/index';
import { newXlsxObjectIdentity } from './objectIdentity.js';
import { xr10 } from './revisionIdentifiers.js';
import { inspectXlsxPartTree, readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix as path } from 'node:path';
import '@mokrew/document/opc/opc/package';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import { applyXlsxDefinedNameEdit } from './definedNameEditor.js';
import { inspectXlsxPackage } from './package.js';
import { addNativeSlicerDrawing } from './spreadsheetDrawingEditor.js';
import { applyXlsxPivotTimeline } from './pivotTimelineEditor.js';
import { writePivotRows } from './pivotGroupEditor.js';
import { planXlsxPivotFieldFilter } from '../ast/pivotRevision.js';
import { applyXlsxPivotRevisionParts } from './pivotDefinitionEditor.js';
import { setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE as x14,XLSX_WORKSHEET_EXTENSION_X15_NAMESPACE as x15 } from './worksheetExtension.js';

// External for Mac dispatches by the original URI spelling. Match case-insensitively on read.
const workbookExtension='{BBE1A952-AA13-448e-AADC-164F8A28A991}';
const tableWorkbookExtension='{46BE6895-7355-4a93-B00E-2C351335B9C9}';
const sheetExtension='{A8765BA9-456A-4dab-B4F3-ACF838C121DE}';
const cacheExtension='{725AE2AE-9491-48be-B2B4-4EB974FC3084}';
const relationship='http://schemas.microsoft.com/office/2007/relationships/';
const attr=(local: string,value: unknown)=>({name:ooxmlName('',local,''),value:String(value)});
const namespace=(prefix: string,uri: string)=>({name:ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),value:uri});
const make=(prefix: string,local: string,ns: string,attrs: OoxmlXmlAttribute[]=[],children: OoxmlXmlNode[]=[])=>ooxmlElement(ooxmlName(prefix,local,ns),attrs,children);
const xml14=(local: string,attrs: any[]=[],children: OoxmlXmlElement[]=[])=>make('x14',local,x14,attrs,children);
const attrValue=(node: OoxmlXmlElement,key: string)=>getOoxmlAttribute(node,'',key);

function pivotTarget(ast: SpreadsheetSnapshot,request: Record<string, any>) {
  const sheet=ast.worksheets.get(request.sheetId);
  const catalog=ast.workbook.advancedData;
  const position=typeof request.cell==='string'?sheetAddress(request.cell):undefined;
  const pivot=catalog?.pivotTables?.find((report: Record<string, any>)=>{
    if(report.sourcePart!==sheet?.partPath) return false;
    if(typeof request.pivotId==='string') return report.id===request.pivotId;
    const range=position&&report.location&&sheetRange(report.location.reference);
    return range&&position.row>=range.start.row&&position.row<=range.end.row
      &&position.column>=range.start.column&&position.column<=range.end.column;
  });
  if(!sheet||sheet.opaqueSource||sheet.protection?.sheet||!pivot) return;
  const cache=catalog?.pivotCacheDefinitions?.find((item: Record<string, unknown>)=>item.cacheId===pivot.cacheId
    &&(!pivot.cachePartPath||pivot.cachePartPath===item.partPath));
  if(!cache||cache.source.kind!=='worksheet'||!cache.records||cache.timelineData) return;
  const existing=new Set((catalog.pivotLinks?.slicers??[]).filter((link: Record<string, unknown>)=>link.extensionCacheId===cache.extensionCacheId)
    .map((item: Record<string, any>)=>item.field.toLocaleLowerCase('und')));
  const candidates=cache.fields.filter((field: Record<string, any>)=>field.databaseField&&!field.group&&!field.formula
    &&(field.sharedItems.length || (new Set(cache.records.rows.map((r: any)=>r[field.index])).size<=1000))
    &&field.sharedItems.length<=1000&&!existing.has(field.name.toLocaleLowerCase('und')));
  return {sheet,pivot,cache,candidates};
}

export function readXlsxPivotSlicerOptions(ast: SpreadsheetSnapshot,request: Record<string, unknown>) {
  const target=pivotTarget(ast,request);
  if(!target) return {error:'Select a local worksheet-backed PivotTable with a saved cache'};
  if(ast.workbook.conformance!=='transitional') return {error:'Adding a Microsoft slicer requires a Transitional XLSX workbook'};
  return {pivotId:target.pivot.id,name:target.pivot.name,fields:target.candidates.map(({index,name}: Record<string, any>)=>({index,name}))};
}

function updatePart(entries: Map<string, Uint8Array>,part: string,edit: (...args: any[]) => any) {
  const document=readXlsxPartTree(entries, part);
  const root=document.children.find(node=>node.kind==='element');
  if(!root) throw new Error('Missing XLSX XML root '+part);
  edit(root);
  writeXlsxPartTree(entries, part, document);
}

function extensions(root: OoxmlXmlElement,uri: string) {
  const ns=root.name.namespaceUri;
  const prefix=root.name.prefix;
  let list=firstOoxmlElement(root,ns,'extLst');
  if(!list) root.children.push(list=make(prefix,'extLst',ns));
  // In a slicerCacheDefinition the list is x14:extLst but its children
  // have the main SpreadsheetML namespace. Also accept our older x14:ext.
  const extNs=ns===x14?OOXML_NAMESPACE.spreadsheetml:ns;
  let extension=childOoxmlElements(list).find(item=>item.name.localName==='ext'&&
    [extNs,ns].includes(item.name.namespaceUri)&&attrValue(item,'uri')?.trim().toUpperCase()===uri.toUpperCase());
  if(!extension)list.children.push(extension=make(prefix,'ext',ns,[attr('uri',uri)]));
  else setOoxmlAttribute(extension,ooxmlName('','uri',''),uri);
  if(extension.name.namespaceUri!==extNs){
    extension.name=ooxmlName('x','ext',extNs);
    if(!extension.attributes.some(a=>a.name.namespaceUri===OOXML_NAMESPACE.xmlns&&a.name.localName==='x'))
      extension.attributes.push(namespace('x',extNs));
  }
  return extension;
}

function addReference(root: OoxmlXmlElement,uri: string,listName: string,local: string,id: string,relationNamespace: string) {
  const ext=extensions(root,uri);
  const isTableList=uri===tableWorkbookExtension;
  let container=firstOoxmlElement(ext,isTableList?x15:x14,listName);
  if(!container)ext.children.push(container=isTableList?
    make('x15',listName,x15,[namespace('x15',x15),namespace('x14',x14)]):xml14(listName,[namespace('x14',x14)]));
  const link={name:ooxmlName('r', 'id',relationNamespace),value:id};
  container.children.push(make(isTableList?'x14':container.name.prefix,local,x14,[namespace('r',relationNamespace),link]));
}

export function insertXlsxPivotSlicer(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,command: SpreadsheetEdit) {
  const target=pivotTarget(ast,command);
  const field=target?.candidates.find((item: Record<string, unknown>)=>item.index===command.field);
  const point=typeof command.cell==='string'?sheetAddress(command.cell):undefined;
  const profile=inspectXlsxPackage(entries).profile;
  if(profile.spreadsheetml!==OOXML_NAMESPACE.spreadsheetml||!target||!field||!point)
    throw new Error('Choose an available categorical field and a valid slicer anchor');
  const {sheet,pivot,cache}=target;
  if(!field.sharedItems.length){
    // Only promote this field to shared values. Keep report definitions and other record columns byte-stable.
    const sharedItems: any[]=[],ids=new Map(),ns=profile.spreadsheetml;
    updatePart(entries,cache.records.partPath,root=>{
      for(const row of childOoxmlElements(root,ns,'r')){
        const value=childOoxmlElements(row,ns)[field.index];
        if(!value||!['s','n','b','e','d','m'].includes(value.name.localName))throw new Error('无法读取透视缓存项目。');
        const key=value.name.localName+':'+attrValue(value,'v');
        if(!ids.has(key)){ids.set(key,sharedItems.length);sharedItems.push(value)}
        row.children[row.children.indexOf(value)]=make(value.name.prefix,'x',ns,[attr('v',ids.get(key))]);
      }
    });
    if(!sharedItems.length||sharedItems.length>1000)throw new Error('无法建立切片器项目。');
    updatePart(entries,cache.partPath,root=>{
      const node=childOoxmlElements(firstOoxmlElement(root,ns,'cacheFields')!,ns,'cacheField')[field.index]!;
      const items=firstOoxmlElement(node,ns,'sharedItems')??make(node.name.prefix,'sharedItems',ns);
      if(!node.children.includes(items))node.children.unshift(items);
      setOoxmlAttribute(items,ooxmlName('','count',''),String(sharedItems.length));
      items.children=sharedItems;
    });
    return createSlicer(entries,ast,command,profile,sheet,{...field,sharedItems},point,pivot,cache);
  }
  return createSlicer(entries,ast,command,profile,sheet,field,point,pivot,cache);
}

export function insertTableSlicer(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,command: SpreadsheetEdit) {
  const sheet=ast.worksheets.get(command.sheetId);
  const table=sheet?.tables?.find((item: Record<string, unknown>)=>item.id===command.tableId);
  const field=table?.columns?.[command.field];
  const point=sheetAddress(command.cell);
  const profile=inspectXlsxPackage(entries).profile;
  if(!table?.filter || !field || !point || sheet.opaqueSource || sheet.protection?.sheet || !Number.isInteger(command.field)
    || profile.spreadsheetml!==OOXML_NAMESPACE.spreadsheetml) throw new Error('请选择带筛选表头的本地表格列。');
  return createSlicer(entries,ast,command,profile,sheet,field,point,undefined,undefined,table);
}

export function editSheetSlicer(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,command: SpreadsheetEdit) {
  const sheet=ast.worksheets.get(command.sheetId);
  const link=ast.workbook.advancedData?.pivotLinks?.slicers?.find((item: Record<string, unknown>)=>item.partPath===command.cachePart);
  const view=link?.views.find((view: Record<string, unknown>)=>view.sheetPart===sheet?.partPath&&view.name===command.name);
  if(!view||sheet.protection?.sheet||!Number.isInteger(command.columns)||command.columns<1||command.columns>12||
    !Number.isFinite(command.height)||command.height<=0||command.height>10||!command.caption?.trim()||command.caption.length>100)
    throw new Error('请检查切片器标题、列数和按钮高度。');
  updatePart(entries,view.partPath,root=>{
    const node=childOoxmlElements(root,x14,'slicer').find(item=>attrValue(item,'name')===view.name);
    if(!node)throw new Error('切片器已移动或移除。');
    // Remove stale private flags whenever native properties are changed.
    // Otherwise a previously hidden source can never be made visible again.
    const privateKey='urn:mokrew:xlsx:slicer:1';
    node.attributes=node.attributes.filter(a=>a.name.namespaceUri!==privateKey||
      !(a.name.localName==='hideEmpty'&&command.missingMode!==undefined||
        a.name.localName==='descending'&&command.descending!==undefined));
    if(command.buttonWidth!==undefined){
      if(!Number.isFinite(command.buttonWidth)||command.buttonWidth<=0||command.buttonWidth>100)throw new Error('请检查切片器按钮宽度。');
      const mk='urn:mokrew:xlsx:slicer:1',mc='http://schemas.openxmlformats.org/markup-compatibility/2006';
      const declare=(name: string,uri: string)=>{
        let key=name,i=0;
        while(root.attributes.some((a: OoxmlXmlAttribute)=>a.name.prefix==='xmlns'&&a.name.localName===key&&a.value!==uri))key=name+(++i);
        setOoxmlAttribute(root,ooxmlName('xmlns',key,OOXML_NAMESPACE.xmlns),uri);
        return key;
      };
      const prefix=declare('mk',mk);
      const ignore=new Set((getOoxmlAttribute(root,mc,'Ignorable')||'').split(' ').filter(Boolean));
      ignore.add(prefix);
      setOoxmlAttribute(root,ooxmlName(declare('mc',mc),'Ignorable',mc),[...ignore].join(' '));
      for(const [key,value] of Object.entries({buttonWidth:Math.round(command.buttonWidth*360000),
          ...(link.kind!=='olap'&&command.missingMode!==undefined?{hideEmpty:command.missingMode==='hide'?1:0}:{}),
          ...(command.descending!==undefined?{descending:command.descending?1:0}:{})}))
        setOoxmlAttribute(node,ooxmlName(prefix,key,mk),String(value));
    }
    for (const [key,value] of Object.entries({columnCount:command.columns,rowHeight:Math.round(360000*command.height),
      ...(command.showCaption!==undefined?{showCaption:Number(Boolean(command.showCaption))}:{}),
      ...(command.style&&/^SlicerStyle(?:Light|Dark)[1-9]$/u.test(command.style)?{style:command.style}:{}),caption:command.caption}))
      setOoxmlAttribute(node,ooxmlName('',key,''),String(value));
  });
  // External drops ignorable slicer attributes. Only use the hidden cache name
  // we own, never replace a user comment or share a width across views.
  if(command.buttonWidth!==undefined && link.views.length===1 && /^MokrewFilter[1-9]\d*$/u.test(link.name)
    && view.name===link.name.replace('Filter','Slicer')){
    updatePart(entries,ast.workbook.partPath,root=>{
      const ns=root.name.namespaceUri;
      const names=firstOoxmlElement(root,ns,'definedNames');
      const owned=names&&childOoxmlElements(names,ns,'definedName').find(n=>attrValue(n,'name')===link.name
        &&attrValue(n,'localSheetId')===undefined && ['1','true'].includes(attrValue(n,'hidden')!)
        &&n.children.length===1&&(n.children[0]! as OoxmlXmlText).value==='#N/A');
      const comment=owned&&attrValue(owned,'comment');
      if(owned&&(!comment||/^MokrewSlicerWidth=\d{1,8}$/u.test(comment)))
        setOoxmlAttribute(owned,ooxmlName('','comment',''),'MokrewSlicerWidth='+Math.round(command.buttonWidth*360000));
    });
  }
  if(['table','tabular','olap'].includes(link.kind))updatePart(entries,link.partPath,root=>{
    const level=link.kind==='olap'?link.olap?.levels[view.level??0]:undefined;
    const data=firstOoxmlElement(root,x14,'data');
    const node=link.kind==='table'?
      firstOoxmlElement(extensions(root,'{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}'),x15,'tableSlicerCache'):
      level?childOoxmlElements(firstOoxmlElement(firstOoxmlElement(data!,x14,'olap')!,x14,'levels')!,x14,'level')[view.level??0]:
      data&&firstOoxmlElement(data,x14,'tabular');
    if(!node)throw new Error('未找到切片器源。');
    if(command.descending!==undefined)setOoxmlAttribute(node,ooxmlName('','sortOrder',''),command.descending?'descending':'ascending');
    if(command.missingMode===undefined)return;
    if(!['hide','none','showItemsWithDataAtTop','showItemsWithNoData'].includes(command.missingMode))
      throw new Error('无数据项显示方式无效。');
    const group=extensions(root,'{470722E0-AACD-4C17-9CDC-17EF765DBC7E}');
    let hide=firstOoxmlElement(group,x15,'slicerCacheHideItemsWithNoData');
    if(command.missingMode==='hide'&&!hide){
      hide=make('x15','slicerCacheHideItemsWithNoData',x15,[namespace('x15',x15)]);
      group.children.push(hide);
    }
    if(level&&hide){
      const key='slicerCacheOlapLevelName';
      const existing=childOoxmlElements(hide,x15,key).find(entry=>attrValue(entry,'uniqueName')===level.uniqueName);
      if(command.missingMode==='hide'&&!existing){
        const items=level.ranges.flatMap((range: Record<string, unknown>)=>range.items);
        if(items.length!==level.count)throw new Error('该层级的缓存不完整，无法确定无数据项数量。');
        hide.children.push(make('x15',key,x15,[namespace('x15',x15),attr('uniqueName',level.uniqueName),
          attr('count',items.filter((item: Record<string, unknown>)=>item.noData).length)]));
      }else if(command.missingMode!=='hide'&&existing)hide.children.splice(hide.children.indexOf(existing),1);
      setOoxmlAttribute(hide,ooxmlName('','count',''),String(childOoxmlElements(hide,x15,key).length));
    }
    if(command.missingMode!=='hide'){
      if(hide&&(!level||!childOoxmlElements(hide,x15,'slicerCacheOlapLevelName').length))
        group.children.splice(group.children.indexOf(hide),1);
      const list=firstOoxmlElement(root,x14,'extLst')!;
      if(!childOoxmlElements(group).length)list.children.splice(list.children.indexOf(group),1);
      if(!childOoxmlElements(list).length)root.children.splice(root.children.indexOf(list),1);
      setOoxmlAttribute(node,ooxmlName('','crossFilter',''),command.missingMode);
    }
  });
}

function createSlicer(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,command: SpreadsheetEdit,profile: XlsxNamespaceProfile,sheet: XlsxWorkbookSheetModel,field: Record<string, any>,point: any,pivot: OoxmlXmlElement | undefined,cache: Record<string, any> | undefined,table?: Record<string, any>) {
  const owner=ast.workbook.sheets.find(item=>item.id===sheet.id);
  const folder=path.dirname(ast.workbook.partPath);
  // MS-XLSX §2.6.11 permits exactly one slicers relationship per worksheet.
  // Each field has its own cache, but all its views share the worksheet part.
  const existingViews=ast.workbook.advancedData?.pivotLinks?.slicers?.flatMap((link: Record<string, unknown>)=>link.views)??[];
  const existingPart=existingViews.find((view: Record<string, unknown>)=>view.sheetPart===sheet.partPath)?.partPath;
  // Inherit uid presence separately for views and caches. The two sets
  // need not share a policy. Only inspect a bound part of each type.
  const uidAttributes=(part: string,isView: boolean)=>{
    if(!part)return [];
    const root=inspectXlsxPartTree(entries,part).children.find(n=>n.kind==='element');
    const node=isView?firstOoxmlElement(root!,x14,'slicer'):root;
    if(getOoxmlAttribute(node,xr10,'uid')===undefined)return [];
    return [namespace('xr10',xr10),{name:ooxmlName('xr10','uid',xr10),value:newXlsxObjectIdentity(entries)}];
  };
  const cacheId=uidAttributes(ast.workbook.advancedData?.pivotLinks?.slicers?.[0]?.partPath,false);
  const viewId=uidAttributes(existingViews[0]?.partPath,true);
  let index=1;
  let filterPart;
  let viewPart;
  do {
    filterPart=path.join(folder,'slicerCaches','mokrewFilter'+index+'.xml');
    viewPart=path.join(folder,'slicers','mokrewSlicer'+index+'.xml');
    if(!entries.has(filterPart)&&!entries.has(viewPart)&&!existingViews.some((v: Record<string, any>)=>v.name.toLowerCase()==='mokrewslicer'+index)
      &&!ast.workbook.definedNames?.some((n: Record<string, any>)=>n.name.toLowerCase()==='mokrewfilter'+index)
      &&!ast.workbook.advancedData?.pivotLinks?.slicers?.some((n: Record<string, any>)=>n.name.toLowerCase()==='mokrewfilter'+index)) break;
    index++;
  }while(index<100_000);
  if(index>=100_000) throw new Error('Workbook slicer part limit exceeded');
  const name='MokrewSlicer'+index;
  const filter='MokrewFilter'+index;
  const model=readXlsxPackageGraph(entries);
  const attach=(source: string,part: string,type: string)=>{
    const ids=new Set(model.relationshipSets.find(set=>set.sourcePart===source)?.relationships.map(item=>item.id));
    let next=1;
    while(ids.has('rIdMokrewSlicer'+next))next++;
    const id='rIdMokrewSlicer'+next;
    updateOoxmlRelationships(entries,source,{upsert:[{
      id,target:path.relative(path.dirname(source),part),type:relationship+type,targetMode:'Internal',
    }]}, xlsxPartDrafts(entries));
    return id;
  };
  applyXlsxDefinedNameEdit(entries,{name:filter,formula:'#N/A',hidden:true} as XlsxDefinedNameEdit);
  const workbookId=attach(ast.workbook.partPath,filterPart,'slicerCache');
  const sheetId=existingPart?undefined:attach(sheet.partPath,viewPart,'slicer');
  let internalId=table?0:cache!.extensionCacheId;
  if(!table&&!internalId){
    // §2.6.33 permits a missing/zero ID until a slicer uses the cache.
    const used=new Set(ast.workbook.advancedData.pivotCacheDefinitions.map((item: Record<string, unknown>)=>item.extensionCacheId));
    internalId=1;
    while(used.has(internalId))internalId++;
    if(internalId>0xffffffff)throw new Error('No extension pivot cache ID is available');
    updatePart(entries,cache!.partPath,root=>{
      const holder=extensions(root,cacheExtension);
      const marker=firstOoxmlElement(holder,x14,'pivotCacheDefinition');
      if(marker)setOoxmlAttribute(marker,ooxmlName('','pivotCacheId',''),String(internalId));
      else holder.children.push(xml14('pivotCacheDefinition',[namespace('x14',x14),attr('pivotCacheId',internalId)]));
    });
  }
  updatePart(entries,ast.workbook.partPath,root=>addReference(root,table?tableWorkbookExtension:workbookExtension,'slicerCaches','slicerCache',
    workbookId,profile.relationshipAttributes));
  if(sheetId)updatePart(entries,sheet.partPath,root=>addReference(root,sheetExtension,'slicerList','slicer',sheetId,profile.relationshipAttributes));

  const doc = (node: OoxmlXmlElement) => ({ kind: 'document', children: [node] });
  if (table) {
    const root=xml14('slicerCacheDefinition',[namespace('x14',x14),...cacheId,attr('name',filter),attr('sourceName',field.name)]);
    extensions(root,'{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}').children.push(make('x15','tableSlicerCache',x15,[
      namespace('x15',x15),attr('tableId',table.numericId),attr('column',field.id),
    ]));
    writeXlsxPartTree(entries,filterPart,doc(root));
  } else {
  const binding=xml14('pivotTable',[attr('tabId',owner!.sheetId),attr('name',pivot!.name)]);
  const itemList=xml14('items',[attr('count',field.sharedItems.length)],field.sharedItems.map((_: unknown,item: number)=>
    xml14('i',[attr('x',item),attr('s',1)])));
  const data=xml14('data',[],[xml14('tabular',[attr('pivotCacheId',internalId)],[itemList])]);
  writeXlsxPartTree(entries, filterPart, doc(xml14('slicerCacheDefinition',[namespace('x14',x14),...cacheId,attr('name',filter),attr('sourceName',field.name)],[
    xml14('pivotTables',[],[binding]),data,
  ])));
  }
  const title=typeof command.caption==='string'&&command.caption.trim()?command.caption.trim():field.name;
  if(title.length>100) throw new Error('A slicer caption can contain at most 100 characters');
  const view=xml14('slicer',[...viewId,attr('name',name),attr('cache',filter),attr('caption',title),attr('rowHeight',table?226800:219075),
    attr('style','SlicerStyleLight2')]);
  if(existingPart)updatePart(entries,existingPart,root=>{
    if(root.name.namespaceUri!==x14||root.name.localName!=='slicers')
      throw new Error('无法更新工作表的切片器列表。');
    view.name=ooxmlName(root.name.prefix,'slicer',x14);
    const ext=firstOoxmlElement(root,x14,'extLst');
    root.children.splice(ext?root.children.indexOf(ext):root.children.length,0,view);
  });
  else writeXlsxPartTree(entries, viewPart, doc(xml14('slicers',[namespace('x14',x14)],[view])));
  updateOoxmlContentTypes(entries,{overrides:{[filterPart]:'application/vnd.ms-excel.slicerCache+xml',
    ...(!existingPart&&{[viewPart]:'application/vnd.ms-excel.slicer+xml'})}}, xlsxPartDrafts(entries));
  addNativeSlicerDrawing(entries,{sheetId:sheet.id,name,table:!!table,caption:title,anchor:{kind:'oneCell',from:point,
    width:table?5.07*96/2.54:204,height:table?6.22*96/2.54:Math.min(255,Math.max(120,(field.sharedItems.length+1)*25))}});
}

export function applyXlsxPivotSlicerFilter(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,command: SpreadsheetEdit) {
  const {pivotLinks,pivotTables,pivotCacheDefinitions}=ast.workbook.advancedData??{};
  const sheet=ast.worksheets.get(command.sheetId);
  const control=pivotLinks?.slicers.find((item: Record<string, any>)=>item.kind==='tabular'&&item.partPath===command.cachePart
    && item.views.some((view: Record<string, any>)=>view.sheetPart===sheet?.partPath&&view.name===command.name));
  if(!sheet||sheet.protection?.sheet||!control) throw new Error('The selected native slicer is not available');
  const cache=pivotCacheDefinitions.find((item: Record<string, unknown>)=>item.extensionCacheId===control.extensionCacheId&&!item.timelineData);
  const field=cache?.fields.find((item: Record<string, any>)=>item.name.toLocaleLowerCase('und')===control.field.toLocaleLowerCase('und'));
  const reports=control.references.map((ref: Record<string, any>)=>pivotTables.find((table: Record<string, any>)=>{
    const owner=ast.workbook.sheets.find(item=>item.partPath===table.sourcePart);
    return owner?.sheetId===ref.sheetId&&table.name.toLocaleLowerCase('und')===ref.name.toLocaleLowerCase('und');
  }));
  if(!cache||!field||reports.some((report: unknown)=>!report)||!reports.length) throw new Error('The slicer references an unavailable PivotTable cache');
  const candidates=new Set(control.items.map((item: Record<string, unknown>)=>item.index));
  const selected=Array.isArray(command.items)?new Set<number>(command.items):undefined;
  if(!selected?.size||selected.size!==command.items.length||selected.size>candidates.size
      ||[...selected].some(id=>!Number.isInteger(id)||!candidates.has(id)||id>=field.sharedItems.length))
    throw new Error('Select at least one available slicer item');
  const pivot=reports[0];
  const destination=ast.workbook.sheets.find(item=>item.partPath===pivot.sourcePart);
  applyXlsxPivotFieldFilter(entries,ast,{sheetId:destination!.id,pivotId:pivot.id,controlPart:control.partPath,
    filters:[{field:field.index,items:command.items}]});
}

function writeChoices(entries: Map<string, Uint8Array>,control: Record<string, any>,selected: Set<number>) {
  updatePart(entries,control.partPath,root=>{
    const data=firstOoxmlElement(root,x14,'data');
    const tabular=firstOoxmlElement(data!,x14,'tabular');
    const items=firstOoxmlElement(tabular!,x14,'items');
    for(const item of childOoxmlElements(items!,x14,'i')) setOoxmlAttribute(item,ooxmlName('','s',''),
      selected.has(Number(attrValue(item,'x')))?'1':'0');
  });
}

// Cell filters and slicer clicks share a transaction. Propagate the linked field only,
// retaining any independent member filters in each connected report.
export function applyXlsxPivotFieldFilter(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,command: SpreadsheetEdit) {
  const change=planXlsxPivotFieldFilter(ast,command);
  if(!change) return;
  if(change.timeline) return applyXlsxPivotTimeline(entries,ast,change.timeline);
  const {table,scope,fields,controls}=change;
  const changes: Record<string, any>[]=[change];
  const linked=new Map();
  const catalog=ast.workbook.advancedData;
  for(const control of controls){
    const field=requirePivot(fields.find(field=>field.name.toLowerCase()===control.field.toLowerCase()));
    const selected=requirePivot(scope.axisSelections.get(field.index));
    if([...selected].some(index=>!control.items.some((item: Record<string, unknown>)=>item.index===index)))
      throw new Error('A selected member is unavailable in the linked slicer.');
    for(const view of control.views){
      const sheet=[...ast.worksheets.values()].find(sheet=>sheet.partPath===view.sheetPart);
      if(!sheet||sheet.protection?.sheet) throw new Error('A connected slicer is on a protected sheet.');
    }
    for(const ref of control.references){
      const owner=ast.workbook.sheets.find(sheet=>sheet.sheetId===ref.sheetId);
      const report=catalog.pivotTables.find((pivot: Record<string, any>)=>pivot.sourcePart===owner?.partPath && pivot.cacheId===table.cacheId
        &&pivot.name.toLowerCase()===ref.name.toLowerCase());
      if(!report) throw new Error('A linked report is unavailable.');
      if(report.id===table.id) continue;
      const update=linked.get(report.id)??{sheetId:owner!.id,pivotId:report.id,filters:[],controlPart:control.partPath};
      update.filters.push({field:field.index,items:[...selected]});
      linked.set(report.id,update);
    }
  }
  for(const update of linked.values()) changes.push(planXlsxPivotFieldFilter(ast,update)!);
  for(const report of changes){
    if(report.plan) applyXlsxPivotRevisionParts(entries,report.plan);
    else writePivotRows(entries,ast,report.table,report.scope.axisSelections);
  }
  for(const control of controls){
    const field=requirePivot(fields.find(field=>field.name.toLowerCase()===control.field.toLowerCase()));
    writeChoices(entries,control,requirePivot(scope.axisSelections.get(field.index)));
  }
}

export function connectXlsxPivotSlicers(entries: Map<string, Uint8Array>,ast: SpreadsheetSnapshot,edit: SpreadsheetEdit){
  const sheet=ast.worksheets.get(edit.sheetId),catalog=ast.workbook.advancedData;
  const pivot=catalog?.pivotTables.find((t: Record<string, unknown>)=>t.id===edit.pivotId&&t.sourcePart===sheet?.partPath);
  const cache=pivot&&catalog.pivotCacheDefinitions.find((c: Record<string, unknown>)=>c.cacheId===pivot.cacheId);
  const owner=ast.workbook.sheets.find(s=>s.id===edit.sheetId);
  if(!owner||sheet?.protection?.sheet||!cache?.extensionCacheId||!Array.isArray(edit.connections))
    throw new Error('无法更新报表连接。');
  const pending=new Map(),filters=[];
  const match=(ref: Record<string, any>)=>ref.name.toLowerCase()===pivot.name.toLowerCase()&&ref.sheetId===owner.sheetId;
  const seen=new Set();
  for(const requested of edit.connections){
    const control=catalog.pivotLinks.slicers.find((link: Record<string, unknown>)=>link.kind==='tabular'&&link.partPath===requested.cachePart&&link.extensionCacheId===cache.extensionCacheId);
    if(!control||seen.has(control)||typeof requested.connected!=='boolean')throw new Error('切片器连接已变更，请重新选择。');
    seen.add(control);
    if(control.references.some(match)===requested.connected)continue;
    if(!requested.connected&&control.references.length<=1)throw new Error('请至少保留一个连接的数据透视表。');
    if(control.views.some((view: Record<string, unknown>)=>[...ast.worksheets.values()].find(s=>s.partPath===view.sheetPart)?.protection?.sheet))
      throw new Error('切片器所在工作表受保护，无法更改连接。');
    pending.set(control,requested);
    if(control.items.some((i: Record<string, unknown>)=>!i.selected)){
      const field=cache.fields.find((f: Record<string, any>)=>f.name.toLowerCase()===control.field.toLowerCase());
      if(!field)throw new Error('找不到切片器的源字段。');
      filters.push({field:field.index,items:control.items.filter((i: Record<string, unknown>)=>!requested.connected||i.selected).map((i: Record<string, unknown>)=>i.index)});
    }
  }
  if(filters.length){
    // Resolve the new target against the same AST as a slicer click. A detached
    // field still participates for this one calculation so its selection clears.
    const links=catalog.pivotLinks;
    const slicers=links.slicers.map((c: Record<string, any>)=>pending.get(c)?.connected?
      {...c,references:[...c.references,{name:pivot.name,sheetId:owner.sheetId}]}:c);
    const advancedData={...catalog,pivotLinks:{...links,slicers}};
    const draft={...ast,workbook:{...ast.workbook,advancedData}};
    const change=planXlsxPivotFieldFilter(draft,{sheetId:owner.id,pivotId:pivot.id,filters,controlPart:pending.keys().next().value.partPath});
    if(change?.plan)applyXlsxPivotRevisionParts(entries,change.plan);
    else if(change?.scope?.hierarchy)writePivotRows(entries,draft,pivot,change.scope.axisSelections);
    else throw new Error('无法同步数据透视表的切片器筛选。');
  }
  for(const [control,requested] of pending){
    updatePart(entries,control.partPath,root=>{
      const node=firstOoxmlElement(root,x14,'pivotTables');
      if(!node)throw new Error('缺少切片器报表连接。');
      if(requested.connected)node.children.push(xml14('pivotTable',[attr('tabId',owner.sheetId),attr('name',pivot.name)]));
      else node.children=node.children.filter(n=>n.kind!=='element'||n.name.localName!=='pivotTable'||
        !match({name:attrValue(n,'name'),sheetId:Number(attrValue(n,'tabId'))}));
    });
  }
}
