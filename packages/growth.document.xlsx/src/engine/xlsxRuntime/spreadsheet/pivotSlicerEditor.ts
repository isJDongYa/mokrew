// @ts-nocheck
import { readXlsxPackageGraph, readXlsxPartTree, writeXlsxPartTree, xlsxPartDrafts } from '../opc/partTrees.js';
import { posix as path } from 'node:path';
import { readArchiveText,writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName,
  serializeOoxmlXml } from '@mokrew/document/opc/ooxml/xmlAst';
import { sheetAddress, sheetRange } from '@mokrew/document/sheet-layout';
import { inspectXlsxPackage } from './package.js';
import { addNativeSlicerDrawing } from './spreadsheetDrawingEditor.js';
import { planXlsxPivotRevision } from '../ast/pivotRevision.js';
import { applyXlsxPivotRevisionParts } from './pivotDefinitionEditor.js';
import { setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { XLSX_WORKSHEET_EXTENSION_X14_NAMESPACE as x14 } from './worksheetExtension.js';

const workbookExtension='{BBE1A952-AA13-448E-AADC-164F8A28A991}';
const sheetExtension='{A8765BA9-456A-4DAB-B4F3-ACF838C121DE}';
const cacheExtension='{725AE2AE-9491-48BE-B2B4-4EB974FC3084}';
const relationship='http://schemas.microsoft.com/office/2007/relationships/';
const attr=(local,value)=>({name:ooxmlName('',local,''),value:String(value)});
const namespace=(prefix,uri)=>({name:ooxmlName('xmlns',prefix,OOXML_NAMESPACE.xmlns),value:uri});
const make=(prefix,local,ns,attrs=[],children=[])=>ooxmlElement(ooxmlName(prefix,local,ns),attrs,children);
const xml14=(local,attrs=[],children=[])=>make('x14',local,x14,attrs,children);
const attrValue=(node,key)=>getOoxmlAttribute(node,'',key);

function pivotTarget(ast,request) {
  const sheet=ast.worksheets.get(request.sheetId);
  const catalog=ast.workbook.advancedData;
  const position=typeof request.cell==='string'?sheetAddress(request.cell):undefined;
  const pivot=catalog?.pivotTables?.find(report=>{
    if(report.sourcePart!==sheet?.partPath) return false;
    if(typeof request.pivotId==='string') return report.id===request.pivotId;
    const range=position&&report.location&&sheetRange(report.location.reference);
    return range&&position.row>=range.start.row&&position.row<=range.end.row
      &&position.column>=range.start.column&&position.column<=range.end.column;
  });
  if(!sheet||sheet.opaqueSource||sheet.protection?.sheet||!pivot) return;
  const cache=catalog?.pivotCacheDefinitions?.find(item=>item.cacheId===pivot.cacheId
    &&(!pivot.cachePartPath||pivot.cachePartPath===item.partPath));
  if(!cache||cache.source.kind!=='worksheet'||!cache.records||cache.timelineData) return;
  const existing=new Set((catalog.pivotLinks?.slicers??[]).filter(link=>link.extensionCacheId===cache.extensionCacheId)
    .map(item=>item.field.toLocaleLowerCase('und')));
  const candidates=cache.fields.filter(field=>field.databaseField&&!field.group&&!field.formula&&field.sharedItems.length>0
    &&field.sharedItems.length<=1000&&!existing.has(field.name.toLocaleLowerCase('und')));
  return {sheet,pivot,cache,candidates};
}

export function readXlsxPivotSlicerOptions(ast,request) {
  const target=pivotTarget(ast,request);
  if(!target) return {error:'Select a local worksheet-backed PivotTable with a saved cache'};
  if(ast.workbook.conformance!=='transitional') return {error:'Adding a Microsoft slicer requires a Transitional XLSX workbook'};
  return {pivotId:target.pivot.id,name:target.pivot.name,fields:target.candidates.map(({index,name})=>({index,name}))};
}

function updatePart(entries,part,edit) {
  const document=readXlsxPartTree(entries, part);
  const root=document.children.find(node=>node.kind==='element');
  if(!root) throw new Error('Missing XLSX XML root '+part);
  edit(root);
  writeXlsxPartTree(entries, part, document);
}

function extensions(root,uri) {
  const ns=root.name.namespaceUri;
  const prefix=root.name.prefix;
  let list=firstOoxmlElement(root,ns,'extLst');
  if(!list) root.children.push(list=make(prefix,'extLst',ns));
  let extension=childOoxmlElements(list,ns,'ext').find(item=>attrValue(item,'uri')?.toUpperCase()===uri);
  if(!extension) list.children.push(extension=make(prefix,'ext',ns,[attr('uri',uri)]));
  return extension;
}

function addReference(root,uri,listName,local,id,relationNamespace) {
  const ext=extensions(root,uri);
  let container=firstOoxmlElement(ext,x14,listName);
  if(!container) ext.children.push(container=xml14(listName,[namespace('x14',x14)]));
  const link={name:ooxmlName('r', 'id',relationNamespace),value:id};
  container.children.push(make(container.name.prefix,local,x14,[namespace('r',relationNamespace),link]));
}

export function insertXlsxPivotSlicer(entries,ast,command) {
  const target=pivotTarget(ast,command);
  const field=target?.candidates.find(item=>item.index===command.field);
  const point=typeof command.cell==='string'?sheetAddress(command.cell):undefined;
  const profile=inspectXlsxPackage(entries).profile;
  if(profile.spreadsheetml!==OOXML_NAMESPACE.spreadsheetml||!target||!field||!point)
    throw new Error('Choose an available categorical field and a valid slicer anchor');
  const {sheet,pivot,cache}=target;
  const owner=ast.workbook.sheets.find(item=>item.id===sheet.id);
  const folder=path.dirname(ast.workbook.partPath);
  let index=1;
  let filterPart;
  let viewPart;
  do {
    filterPart=path.join(folder,'slicerCaches','mokrewFilter'+index+'.xml');
    viewPart=path.join(folder,'slicers','mokrewSlicer'+index+'.xml');
    if(!entries.has(filterPart)&&!entries.has(viewPart)) break;
    index++;
  }while(index<100_000);
  if(index>=100_000) throw new Error('Workbook slicer part limit exceeded');
  const name='MokrewSlicer'+index;
  const filter='MokrewFilter'+index;
  const model=readXlsxPackageGraph(entries);
  const attach=(source,part,type)=>{
    const ids=new Set(model.relationshipSets.find(set=>set.sourcePart===source)?.relationships.map(item=>item.id));
    let next=1;
    while(ids.has('rIdMokrewSlicer'+next))next++;
    const id='rIdMokrewSlicer'+next;
    updateOoxmlRelationships(entries,source,{upsert:[{
      id,target:path.relative(path.dirname(source),part),type:relationship+type,targetMode:'Internal',
    }]}, xlsxPartDrafts(entries));
    return id;
  };
  const workbookId=attach(ast.workbook.partPath,filterPart,'slicerCache');
  const sheetId=attach(sheet.partPath,viewPart,'slicer');
  const internalId=cache.extensionCacheId??Math.max(0,...ast.workbook.advancedData.pivotCacheDefinitions.map(item=>item.extensionCacheId??0))+1;
  if(internalId>0xffffffff) throw new Error('No extension pivot cache ID is available');
  if(cache.extensionCacheId===undefined) updatePart(entries,cache.partPath,root=>{
    extensions(root,cacheExtension).children.push(xml14('pivotCacheDefinition',[namespace('x14',x14),attr('pivotCacheId',internalId)]));
  });
  updatePart(entries,ast.workbook.partPath,root=>addReference(root,workbookExtension,'slicerCaches','slicerCache',
    workbookId,profile.relationshipAttributes));
  updatePart(entries,sheet.partPath,root=>addReference(root,sheetExtension,'slicerList','slicer',sheetId,profile.relationshipAttributes));

  const doc = node => ({ kind: 'document', children: [node] });
  const binding=xml14('pivotTable',[attr('tabId',owner.sheetId),attr('name',pivot.name)]);
  const itemList=xml14('items',[attr('count',field.sharedItems.length)],field.sharedItems.map((_,item)=>
    xml14('i',[attr('x',item),attr('s',1)])));
  const data=xml14('data',[],[xml14('tabular',[attr('pivotCacheId',internalId)],[itemList])]);
  writeXlsxPartTree(entries, filterPart, doc(xml14('slicerCacheDefinition',[namespace('x14',x14),attr('name',filter),attr('sourceName',field.name)],[
    xml14('pivotTables',[],[binding]),data,
  ])));
  const title=typeof command.caption==='string'&&command.caption.trim()?command.caption.trim():field.name;
  if(title.length>100) throw new Error('A slicer caption can contain at most 100 characters');
  const view=xml14('slicer',[attr('name',name),attr('cache',filter),attr('caption',title),attr('rowHeight',219075),
    attr('style','SlicerStyleLight2')]);
  writeXlsxPartTree(entries, viewPart, doc(xml14('slicers',[namespace('x14',x14)],[view])));
  updateOoxmlContentTypes(entries,{overrides:{[filterPart]:'application/vnd.ms-excel.slicerCache+xml',
    [viewPart]:'application/vnd.ms-excel.slicer+xml'}}, xlsxPartDrafts(entries));
  addNativeSlicerDrawing(entries,{sheetId:sheet.id,name,caption:title,anchor:{kind:'oneCell',from:point,
    width:204,height:Math.min(255,Math.max(120,(field.sharedItems.length+1)*25))}});
}

export function applyXlsxPivotSlicerFilter(entries,ast,command) {
  const {pivotLinks,pivotTables,pivotCacheDefinitions}=ast.workbook.advancedData??{};
  const sheet=ast.worksheets.get(command.sheetId);
  const control=pivotLinks?.slicers.find(item=>item.kind==='tabular'&&item.partPath===command.cachePart
    && item.views.some(view=>view.sheetPart===sheet?.partPath&&view.name===command.name));
  if(!sheet||sheet.protection?.sheet||!control) throw new Error('The selected native slicer is not available');
  const cache=pivotCacheDefinitions.find(item=>item.extensionCacheId===control.extensionCacheId&&!item.timelineData);
  const field=cache?.fields.find(item=>item.name.toLocaleLowerCase('und')===control.field.toLocaleLowerCase('und'));
  const reports=control.references.map(ref=>pivotTables.find(table=>{
    const owner=ast.workbook.sheets.find(item=>item.partPath===table.sourcePart);
    return owner?.sheetId===ref.sheetId&&table.name.toLocaleLowerCase('und')===ref.name.toLocaleLowerCase('und');
  }));
  if(!cache||!field||reports.some(report=>!report)||!reports.length) throw new Error('The slicer references an unavailable PivotTable cache');
  const candidates=new Set(control.items.map(item=>item.index));
  const selected=Array.isArray(command.items)?new Set(command.items):undefined;
  if(!selected?.size||selected.size!==command.items.length||selected.size>candidates.size
      ||[...selected].some(id=>!Number.isInteger(id)||!candidates.has(id)||id>=field.sharedItems.length))
    throw new Error('Select at least one available slicer item');
  const accepted=[...selected].map(index=>field.sharedItems[index]);
  const pivot=reports[0];
  const destination=ast.workbook.sheets.find(item=>item.partPath===pivot.sourcePart);
  const plan=planXlsxPivotRevision(ast,{...command,sheetId:destination.id,pivotId:pivot.id},{
    cachePart:cache.partPath,controlPart:control.partPath,field:field.index,pivots:new Set(reports.map(item=>item.id)),
    includes(row){
      const item=row[field.index];
      const raw=item.kind==='blank'?null:item.kind==='error'?item:item.value;
      return accepted.some(value=>Object.is(value,raw)||value?.kind==='error'&&raw?.kind==='error'&&value.code===raw.code);
    },
  });
  applyXlsxPivotRevisionParts(entries,plan);
  updatePart(entries,control.partPath,root=>{
    const data=firstOoxmlElement(root,x14,'data');
    const tabular=firstOoxmlElement(data,x14,'tabular');
    const items=firstOoxmlElement(tabular,x14,'items');
    for(const item of childOoxmlElements(items,x14,'i')) setOoxmlAttribute(item,ooxmlName('','s',''),
      selected.has(Number(attrValue(item,'x')))?'1':'0');
  });
}
