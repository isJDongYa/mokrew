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
import { OOXML_NAMESPACE as ns } from '@mokrew/document/opc/ooxml/namespaces';
import { attr,children,flag,structure,text,type Element } from './linkedExtension.js';
import { child,string,uint,x15,type SourceFeature } from './sourceExtensionHost.js';

export const timeGroupingNamespace='http://schemas.microsoft.com/office/spreadsheetml/2014/11/main';
const extensions={
  dataModel:{uri:'{FCE2AD5D-F65C-4FA6-A056-5C36A1767C68}',namespace:x15},
  modelTimeGroupings:{uri:'{9835A34E-60A6-4A7C-AAB8-D5F71C897F49}',namespace:timeGroupingNamespace},
  cachedUniqueNames:{uri:'{4F2E5C28-24EA-4EB8-9CBF-B6C8F9C3D259}',namespace:x15},
};
type Key=keyof typeof extensions;
type Connection={id:number;name:string;model?:boolean};
const keys:readonly Key[]=['dataModel','modelTimeGroupings','cachedUniqueNames'];
const names=(element:Element,key:Key)=>element.name.localName===key&&element.name.namespaceUri===extensions[key].namespace;
const cacheItems=new Set(['m','n','b','e','s','d']);
const timeTypes=new Set(['years','quarters','monthsindex','months','daysindex','days','hours','minutes','seconds']);

// MS-XLSX §2.2.4.6, .11. x15:dataModel has an x15:extLst of type
// x:CT_ExtensionList, so the inner ext uses SpreadsheetML, not x15.
// A vendor's arbitrary descendants must not create live model bindings.
function payload(owner:Element,expected?:Key) {
  const list=child(owner,'extLst');
  for(const item of children(owner))if(keys.some(k=>names(item,k)))throw new Error('missing model extension wrapper');
  if(!list)return;
  let found:Element|undefined;
  const namespace=owner.name.namespaceUri===x15?ns.spreadsheetml:owner.name.namespaceUri;
  for(const ext of children(list)){
    const uri=attr(ext,'uri')?.trim().toUpperCase();
    const values=children(ext);
    const key=keys.find(k=>uri===extensions[k].uri||names(ext,k)||values.some(value=>names(value,k)));
    if(!key)continue;
    if(key!==expected||ext.name.namespaceUri!==namespace||ext.name.localName!=='ext'||
      uri!==extensions[key].uri||values.length!==1||!names(itemAt(values, 0),key)||text(ext).trim())
      throw new Error('invalid '+key+' extension host');
    if(found)throw new Error('duplicate '+key);
    found=values[0];
  }
  return found;
}

function members(parent:Element,name:string,attrs:string[]=[]) {
  structure(parent,attrs,[name],name);
  const rows=children(parent);
  if(!rows.length)throw new Error('empty '+parent.name.localName);
  return rows;
}

export function workbookDataModel(root:Element,connections:ReadonlyMap<number,Connection>):SourceFeature[] {
  const model=payload(root,'dataModel');
  if(!model)return [];
  structure(model,['minVersionLoad'],['modelTables','modelRelationships','extLst']);
  const minVersionLoad=uint(model,'minVersionLoad','',5);
  if(minVersionLoad<5||minVersionLoad>255)throw new Error('invalid model minVersionLoad');
  const tables=child(model,'modelTables'),relationships=child(model,'modelRelationships');
  const groups=payload(model,'modelTimeGroupings');
  const connectionNames=new Map<string,number|undefined>();
  for(const connection of connections.values())
    connectionNames.set(connection.name,connectionNames.has(connection.name)?undefined:connection.id);
  const tableNames=new Map<string,string|undefined>(),ids=new Set<string>();
  const rows:SourceFeature[]=[];
  if(tables)for(const table of members(tables,'modelTable')){
    structure(table,['id','name','connection'],[]);
    const tableId=string(table,'id'),name=string(table,'name'),connection=string(table,'connection');
    if(ids.has(tableId))throw new Error('duplicate model table id');
    ids.add(tableId);
    const connectionId=connectionNames.get(connection);
    if(connectionId===undefined)throw new Error('missing or ambiguous model table connection');
    tableNames.set(name,tableNames.has(name)?undefined:tableId);
    rows.push({kind:'model-table',tableId,name,connection,connectionId});
  }
  // Both collections are optional. Without a declared table catalogue, the
  // model part may be opaque. Keep names without inventing table identifiers.
  function tableId(name:string){
    const id=tableNames.get(name);
    if(tables&&id===undefined)throw new Error('missing or ambiguous model table');
    return id;
  }
  let relationshipCount=0,groupCount=0,columnCount=0;
  if(relationships)for(const row of members(relationships,'modelRelationship')){
    structure(row,['fromTable','fromColumn','toTable','toColumn'],[]);
    const fromTable=string(row,'fromTable'),toTable=string(row,'toTable');
    rows.push({kind:'model-relationship',fromTable,fromTableId:tableId(fromTable),fromColumn:string(row,'fromColumn'),
      toTable,toTableId:tableId(toTable),toColumn:string(row,'toColumn')});
    relationshipCount++;
  }
  if(groups)for(const group of members(groups,'modelTimeGrouping')){
    const tableName=string(group,'tableName'),columnName=string(group,'columnName'),columnId=string(group,'columnId');
    const columns=members(group,'calculatedTimeColumn',['tableName','columnName','columnId']);
    const groupIndex=groupCount++;
    rows.push({kind:'model-time-grouping',groupIndex,tableName,tableId:tableId(tableName),columnName,columnId,
      columnCount:columns.length});
    for(const column of columns){
      structure(column,['columnName','columnId','contentType','isSelected'],[]);
      const contentType=attr(column,'contentType');
      if(!contentType||!timeTypes.has(contentType))throw new Error('invalid model time contentType');
      if(attr(column,'isSelected')===undefined)throw new Error('missing model time isSelected');
      rows.push({kind:'model-time-column',groupIndex,columnId:string(column,'columnId'),
        columnName:string(column,'columnName'),contentType,isSelected:flag(column,'isSelected')});
      columnCount++;
    }
  }
  rows.unshift({kind:'workbook-data-model',minVersionLoad,explicitVersion:attr(model,'minVersionLoad')!==undefined,
    tableCount:ids.size,relationshipCount,groupCount,columnCount});
  return rows;
}

export function cachedUniqueNames(root:Element,cacheId:number|undefined,connections:ReadonlyMap<number,Connection>):SourceFeature[]{
  payload(root);
  const source=child(root,'cacheSource');
  if(source)payload(source);
  const fields=child(root,'cacheFields');
  if(!fields)return [];
  const rows:SourceFeature[]=[];
  for(const [fieldIndex,field] of children(fields,root.name.namespaceUri,'cacheField').entries()){
    const group=payload(field,'cachedUniqueNames');
    if(!group)continue;
    if(!source||attr(source,'type')!=='external')throw new Error('cachedUniqueNames requires an external cache');
    const connectionId=uint(source,'connectionId');
    if(!connections.get(connectionId)?.model)throw new Error('cachedUniqueNames requires a model connection');
    const fieldName=string(field,'name'),seen=new Set<number>();
    // §2.6.127 calls the ancestor's list CT_Items. In the published SML
    // schemas CT_Items is instead on pivotField. The bound checked here is
    // the cache field's actual sharedItems, never the report's item order.
    const shared=child(field,'sharedItems');
    if(!shared)throw new Error('cannot bind cachedUniqueNames without sharedItems');
    const values=children(shared);
    if(text(shared).trim()||values.some(item=>item.name.namespaceUri!==root.name.namespaceUri||!cacheItems.has(item.name.localName)))
      throw new Error('invalid cache shared item');
    const itemCount=values.length;
    if(uint(shared,'count','',itemCount)!==itemCount)throw new Error('invalid sharedItems count');
    for(const item of members(group,'cachedUniqueName')){
      structure(item,['index','name'],[]);
      const index=uint(item,'index');
      if(index>=itemCount||seen.has(index))throw new Error('invalid or duplicate cachedUniqueName index');
      seen.add(index);
      rows.push({kind:'pivot-cached-unique-name',cacheId,connectionId,fieldName,fieldIndex,index,itemCount,
        indexSource:'sharedItems',name:string(item,'name',65535)});
    }
  }
  return rows;
}
