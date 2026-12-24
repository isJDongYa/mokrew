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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {ooxmlContentTypeForPart} from '@mokrew/document/opc/ooxml/packageModel';
import {parseXlsxCellRangeReference} from './cellReference.js';
import {isMsXlsxPartType} from './customData.js';
import {parseDifferentialFormat} from './styles.js';
import {parseXlsxFilterCriteria,XLSX_ICON_SET_TYPES} from './filter.js';
import {attr,children,flag,guid,linkedParts,structure,xmlRoot,
  type Archive,type Element,type Graph,type Issue,type Part,type Profile,type Sheet} from './linkedExtension.js';

const uri='http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews';
const role='http://schemas.microsoft.com/office/2019/04/relationships/namedSheetView';
const mime='application/vnd.ms-excel.namedsheetviews+xml';
const revision3='http://schemas.microsoft.com/office/spreadsheetml/2016/revision3';
const icons=new Set([...XLSX_ICON_SET_TYPES,'3Stars','3Triangles','5Boxes','NoIcons']);
const named=(e:Element,key:string)=>children(e,uri,key)[0];
type Column={id:number;uid?:string;index:number;name?:string};
type Owner={partPath:string;tableId:number;uid?:string;reference?:string;width?:number;columns:Column[]};
type Ignore=(reason:string)=>void;
type NamedView=Part&{sheetId:string;sheetName:string;id:string;name:string;filters:ReturnType<typeof filters>};
export type NamedSheetViews={items:NamedView[];issues:Issue[]};

function uint(e:Element,key:string) {
  const raw=attr(e,key)?.trim(),n=Number(raw);
  if(!raw||!/^[-+]?\d+$/u.test(raw)||n<0||n>4294967295)throw new Error('invalid '+key);
  return n;
}
const optionalUint=(e:Element,key:string)=>attr(e,key)===undefined?undefined:uint(e,key);
function range(e:Element) {
  const ref=attr(e,'ref');
  if(!ref)throw new Error('missing ref');
  return parseXlsxCellRangeReference(ref.trim().split(':').map(a=>a.replace(/^\$?([a-z]+)\$?([1-9]\d*)$/iu,'$1$2')).join(':'));
}

// §2.3.8.1. Only the current worksheet and its actually bound tableParts
// participate. An unused .rels entry must not give a view another sheet's data.
function owners(entries:Archive,graph:Graph,profile:Profile,path:string) {
  const sml=profile.spreadsheetml;
  const sheet=xmlRoot(entries,path,sml,'worksheet');
  const list:Owner[]=[];
  function add(root:Element,partPath:string,tableId:number,columns:Column[]){
    const auto=children(root,sml,'autoFilter')[0];
    if(!auto)return;
    const ref=attr(auto,'ref')===undefined?undefined:range(auto);
    list.push(omitUndefined({partPath,tableId,columns,uid:attr(auto,'uid',ns.spreadsheetRevision2014)?.trim(),
      reference:ref?.reference,width:ref?ref.end.column-ref.start.column+1:undefined}));
  }
  add(sheet,path,0,[]);
  const links=graph.relationshipSets.find(set=>set.sourcePart===path)?.relationships??[];
  for(const container of children(sheet,sml,'tableParts'))for(const bind of children(container,sml,'tablePart')){
    const relId=attr(bind,'id',profile.documentRelationships);
    const link=links.find((r:{id:string;type:string;targetMode:string})=>r.id===relId&&r.type===profile.documentRelationships+'/table'&&r.targetMode==='Internal');
    if(!link)continue;
    const table=xmlRoot(entries,link.resolvedTarget,sml,'table',revision3);
    const columns=children(table,sml,'tableColumns').flatMap(list=>children(list,sml,'tableColumn'))
      .map((e,index)=>omitUndefined({index,id:uint(e,'id'),uid:attr(e,'uid',revision3)?.trim(),name:attr(e,'name')}));
    add(table,link.resolvedTarget,uint(table,'id'),columns);
  }
  return list;
}
function column(e:Element,owner:Owner|undefined,ignore:Ignore) {
  const colId=uint(e,'colId'),id=attr(e,'id')===undefined?undefined:guid(e,'id');
  if(!owner)return;
  const matches=id?owner.columns.filter(c=>c.uid===id):[];
  if(matches.length>1)throw new Error('ambiguous table column uid');
  const column=matches[0];
  const index=column?.index??colId;
  if(!column&&(owner.width===undefined||index>=owner.width)){
    ignore('unmatched '+e.name.localName+' colId '+colId);
    return;
  }
  const target=column??owner.columns[index];
  return {colId,id,index,matchedBy:column?'columnUid':'colId',tableColumnId:target?.id,columnName:target?.name};
}
function localDxf(e:Element,required:boolean){
  const dxf=named(e,'dxf');
  if(required!==!!dxf)throw new Error('incorrect local dxf on '+e.name.localName);
  if(dxf)return parseDifferentialFormat(dxf,ns.spreadsheetml);
  return undefined;
}
function criterion(e:Element){
  const list=children(e),choice=list[0];
  if(list.length>1||choice&&choice.name.namespaceUri!==ns.spreadsheetml)throw new Error('invalid filter choice');
  return {columnId:uint(e,'colId'),hiddenButton:flag(e,'hiddenButton'),
    showButton:attr(e,'showButton')===undefined||flag(e,'showButton'),
    criteria:choice&&choice.name.localName!=='extLst'?parseXlsxFilterCriteria(choice,ns.spreadsheetml):undefined};
}
function filterColumns(e:Element,owner:Owner|undefined,ignore:Ignore) {
  return children(e,uri,'columnFilter').flatMap(item=>{
    structure(item,['colId','id'],['dxf','filter','extLst'],'filter');
    const binding=column(item,owner,ignore);
    const conditions=children(item,uri,'filter').map(criterion);
    const dxf=localDxf(item,conditions.some(c=>c.criteria?.kind==='color'));
    return binding?[{...binding,dxf,conditions}]:[];
  });
}
function sortCondition(e:Element){
  const rich=e.name.localName==='richSortCondition';
  const allowed=['descending','sortBy','ref','customList','dxfId','iconSet','iconId'];
  if(rich)allowed.push('richSortKey');
  structure(e,allowed,[]);
  const sortBy=attr(e,'sortBy')??'value',iconSet=attr(e,'iconSet')??'3Arrows';
  if(!['value','cellColor','fontColor','icon'].includes(sortBy)||!icons.has(iconSet))throw new Error('invalid sort condition');
  return {reference:range(e).reference,descending:flag(e,'descending'),sortBy,iconSet,
    iconId:optionalUint(e,'iconId'),dxfId:optionalUint(e,'dxfId'),customList:attr(e,'customList'),rich,richSortKey:attr(e,'richSortKey')};
}
function sorting(e:Element,owner:Owner|undefined,ignore:Ignore) {
  const list=named(e,'sortRules');
  if(!list)return;
  structure(list,['caseSensitive','sortMethod'],['sortRule','extLst'],'sortRule');
  const keys=children(list,uri,'sortRule'),method=attr(list,'sortMethod')??'none';
  if(keys.length>64||!['none','stroke','pinYin'].includes(method))throw new Error('invalid sortRules');
  const rules=keys.flatMap(item=>{
    structure(item,['colId','id'],['dxf','sortCondition','richSortCondition']);
    const binding=column(item,owner,ignore);
    const basic=named(item,'sortCondition'),rich=named(item,'richSortCondition');
    if(basic&&rich)throw new Error('multiple sort conditions');
    const condition=basic?sortCondition(basic):rich?sortCondition(rich):undefined;
    const dxf=localDxf(item,condition?.dxfId!==undefined);
    return binding?[{...binding,dxf,condition}]:[];
  });
  return {caseSensitive:flag(list,'caseSensitive'),method,rules};
}

// §2.3.8.2. Stale references are ignored in the semantic projection, never
// applied to live filters, and retained in the original package. The optional
// ref is a historical location and cannot establish a binding.
function filters(e:Element,targets:Owner[],ignore:Ignore){
  return children(e,uri,'nsvFilter').flatMap(filter=>{
    structure(filter,['filterId','ref','tableId'],['columnFilter','sortRules','extLst'],'columnFilter');
    const filterId=guid(filter,'filterId'),tableId=optionalUint(filter,'tableId');
    const requestedRef=attr(filter,'ref')===undefined?undefined:range(filter).reference;
    let matches=targets.filter(t=>t.uid===filterId),matchedBy='filterId';
    if(!matches.length&&tableId!==undefined){
      matches=targets.filter(t=>t.tableId===tableId);
      matchedBy=tableId===0?'worksheet':'tableId';
    }
    if(matches.length>1)throw new Error('ambiguous AutoFilter');
    const owner=matches[0];
    const columns=filterColumns(filter,owner,ignore),sort=sorting(filter,owner,ignore);
    if(!owner){ignore('unmatched nsvFilter '+filterId);return []}
    return [{filterId,tableId,requestedRef,matchedBy,ownerPart:owner.partPath,ownerTableId:owner.tableId,
      reference:owner.reference,columns,sort}];
  });
}

export function inspectNamedSheetViews(entries:Archive,graph:Graph,profile:Profile,sheets:readonly Sheet[]):NamedSheetViews|undefined{
  const {parts,issues}=linkedParts(entries,graph,role,mime);
  if(!parts.length&&!issues.length)return;
  const items:NamedView[]=[],ids=new Set<string>(),claimed=new Set<string>();
  const origins=new Map(sheets.filter(sheet=>sheet.kind==='worksheet').map(sheet=>[sheet.partPath,sheet]));
  for(const part of parts){
    const {partPath,relationshipId,sourcePart}=part;
    const ignore:Ignore=reason=>issues.push({partPath,relationshipId,reason,severity:'ignored'});
    try{
      const sheet=origins.get(sourcePart);
      if(!sheet||claimed.has(partPath))throw new Error('expected a single worksheet owner');
      claimed.add(partPath);
      for(const link of graph.relationshipSets.find(set=>set.sourcePart===partPath)?.relationships??[]){
        if(link.targetMode!=='Internal')continue;
        const type=ooxmlContentTypeForPart(graph.contentTypes,itemAt(link.resolvedTarget.split(/[?#]/u,1), 0));
        if(type&&isMsXlsxPartType(type.toLowerCase()))throw new Error('forbidden outgoing MS-XLSX relationship');
      }
      const root=xmlRoot(entries,partPath,uri,'namedSheetViews',uri);
      structure(root,[],['namedSheetView','extLst'],'namedSheetView');
      const names=new Set<string>(),views=children(root,uri,'namedSheetView');
      if(!views.length)throw new Error('empty namedSheetViews');
      const targets=owners(entries,graph,profile,sourcePart);
      for(const view of views){
        structure(view,['id','name'],['nsvFilter','extLst'],'nsvFilter');
        const id=guid(view,'id'),name=attr(view,'name');
        if(!name||[...name].length>127||/[;\t-\r]|^ | $/u.test(name))throw new Error('invalid named sheet view name');
        if(names.has(name)||ids.has(id))throw new Error('duplicate named sheet view name or id');
        names.add(name);
        ids.add(id);
        if(name.startsWith('_xlnsv.')){ignore('reserved named sheet view name');continue}
        items.push({...part,sheetId:sheet.id,sheetName:sheet.name,id,name,filters:filters(view,targets,ignore)});
      }
    }catch(error){
      issues.push({partPath,relationshipId,reason:error instanceof Error?error.message:'invalid named sheet view',severity:'error'});
    }
  }
  const invalid=new Set(issues.filter(i=>i.severity==='error').map(i=>i.partPath));
  return {items:items.filter(item=>!invalid.has(item.partPath)),issues};
}
