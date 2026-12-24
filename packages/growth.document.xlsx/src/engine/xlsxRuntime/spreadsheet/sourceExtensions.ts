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
import { optionalField } from '@mokrew/contracts/field-values';
import {pivotRefreshSettings,pivotAutoRefresh,pivotDataSourceClean} from './pivotRefreshSettings.js';
import {cachedUniqueNames,workbookDataModel} from './workbookDataModel.js';
import {workbookSettings} from './workbookSettings.js';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';
import {attr,children,flag,structure,xmlRoot,type Archive,type Element,type Graph,type Issue,type Profile} from './linkedExtension.js';
import {child,externalPr,hosted,string,uint,workbookProperties,workbookRoot,x14,x15,x15ac,type SourceFeature} from './sourceExtensionHost.js';

type Cache={partPath:string;relationshipId:string;cacheId?:number;extensionCacheId?:number;cacheGroup?:string;
  source:{connectionId?:number}};
type Query={partPath:string;sourcePart:string;relationshipId:string;connectionId:number};
type Advanced={pivotCacheDefinitions:readonly Cache[];queryTables:readonly Query[];
  pivotTables:readonly {cacheId:number;sourcePart:string}[];
  pivotLinks:{slicers:readonly {kind:string;extensionCacheId?:number}[]}};
type Record=SourceFeature&{partPath:string;relationshipId:string};
export type SourceExtensions={items:Record[];issues:Issue[]};
type Connection={id:number;name:string;olap:boolean;model?:boolean};
const allowedTextTypes=new Set(['general','text','MDY','DMY','YMD','MYD','DYM','YDM','skip','EMD']);

function calculatedMembers(element:Element){
  const members=children(element,ns.spreadsheetml,'calculatedMember');
  if(!members.length||children(element).length!==members.length||uint(element,'count','',members.length)!==members.length)
    throw new Error('invalid calculated member count');
  return members.map(member=>{
    const name=string(member,'name');
    string(member,'mdx');
    const solve=attr(member,'solveOrder')?.trim()??'0';
    if(!/^[+-]?\d+$/u.test(solve)||Number(solve)<-2147483648||Number(solve)>2147483647)
      throw new Error('invalid calculated member solveOrder');
    return {name,solveOrder:Number(solve),set:flag(member,'set')};
  });
}
function readConnection14(element:Element,type:number,connection:Connection,caches:readonly Cache[]){
  const node=hosted(element,x14,'connection','{D79990A0-CA42-45E3-83F4-45C500A0EAA5}');
  if(!node)return;
  if(type!==5)throw new Error('x14 connection requires type 5');
  structure(node,['culture','embeddedDataId'],['calculatedMembers']);
  const culture=attr(node,'culture')===undefined?undefined:string(node,'culture',84);
  const embedded=attr(node,'embeddedDataId')===undefined?undefined:string(node,'embeddedDataId',65535);
  const list=child(node,'calculatedMembers');
  if(list&&(!connection.olap||caches.some(c=>c.source.connectionId===connection.id)))
    throw new Error('calculatedMembers requires an OLAP connection without a pivot cache');
  // Embedded IDs are bound by customData.ts. Do not fetch external data.
  return {kind:'connection-extension-2010',connectionId:connection.id,culture,embeddedData:!!embedded,
    calculatedMembers:list?calculatedMembers(list):[]};
}

// §2.6.91 and §§2.6.119–125. Inspect model data source declarations but
// leave text file paths, database commands and connection strings opaque.
function textProperties(node:Element){
  const list=child(node,'textFields',ns.spreadsheetml);
  if(children(node).length!==Number(!!list))throw new Error('invalid textPr children');
  const fields=list?children(list,ns.spreadsheetml,'textField'):[];
  if(list&&(children(list).length!==fields.length||uint(list,'count','',fields.length)!==fields.length))
    throw new Error('invalid textFields count');
  for(const field of fields){
    if(!allowedTextTypes.has(attr(field,'type')??'general'))throw new Error('invalid textField type');
    uint(field,'position','',0);
  }
  const fileType=attr(node,'fileType')??'win',qualifier=attr(node,'qualifier')??'doubleQuote';
  if(!['win','mac','lin','dos','other'].includes(fileType)||!['doubleQuote','singleQuote','none'].includes(qualifier))
    throw new Error('invalid textPr options');
  for(const key of ['prompt','delimited','tab','space','comma','semicolon','consecutive'])flag(node,key);
  return {fileType,qualifier,codePage:uint(node,'codePage','',1252),firstRow:uint(node,'firstRow','',1),fieldCount:fields.length};
}
function dbProperties(node:Element,feed:boolean){
  structure(node,['connection'],feed?['dbTables']:['dbTables','dbCommand']);
  const tables=child(node,'dbTables'),command=child(node,'dbCommand');
  if(Number(Boolean(tables))+Number(Boolean(command))!==1)throw new Error('expected exactly one dbTables or dbCommand');
  if(feed)string(node,'connection');
  const names:string[]=[];
  if(tables){
    structure(tables,[],['dbTable'],'dbTable');
    for(const table of children(tables)){
      structure(table,['name'],[]);
      names.push(string(table,'name'));
    }
    if(!names.length)throw new Error('empty dbTables');
  }
  if(command){
    structure(command,['text'],[]);
    string(command,'text');
  }
  return {hasCommand:!!command,tableNames:names,hasConnection:attr(node,'connection')!==undefined};
}
function readConnection15(element:Element,type:number,connectionId:number){
  const node=hosted(element,x15,'connection','{DE250136-89BD-433C-8126-D09CA5730AF9}');
  if(!node)return;
  structure(node,['id','model','excludeFromRefreshAll','autoDelete','usedByAddin'],
    ['textPr','modelTextPr','rangePr','oledbPr','dataFeedPr']);
  const id=string(node,'id',65535),model=flag(node,'model');
  if(model&&(id.length||type!==5))throw new Error('model connection requires type 5 and empty id');
  const text=child(node,'textPr'),modelText=child(node,'modelTextPr'),range=child(node,'rangePr');
  const oledb=child(node,'oledbPr'),feed=child(node,'dataFeedPr');
  if((text||modelText)&&type!==103||range&&type!==102||oledb&&type!==100||feed&&type!==101)
    throw new Error('model properties disagree with connection type');
  if(modelText){
    if(!text&&!child(element,'textPr'))throw new Error('modelTextPr requires textPr');
    structure(modelText,['headers'],[]);
  }
  if(range)structure(range,['sourceName'],[]);
  return {kind:'connection-extension-2013',connectionId,modelSourceId:id,model,sourceType:type,
    excludeFromRefreshAll:flag(node,'excludeFromRefreshAll'),autoDelete:flag(node,'autoDelete'),usedByAddin:flag(node,'usedByAddin'),
    headers:modelText?flag(modelText,'headers'):undefined,text:text?textProperties(text):undefined,
    sourceName:range?string(range,'sourceName',65535):undefined,
    database:oledb?dbProperties(oledb,false):feed?dbProperties(feed,true):undefined};
}
function queryExtension(node:Element,query:Query,connections:Map<number,Connection>) {
  const ext=hosted(node,x15,'queryTable','{883FBD77-0823-4A55-B5E3-86C4891E6966}');
  if(!ext)return;
  structure(ext,['clipped','sourceDataName','drillThrough'],[]);
  const sourceDataName=attr(ext,'sourceDataName'),connection=connections.get(query.connectionId);
  if(!connection)throw new Error('missing query connection');
  if(sourceDataName&&connection.name!==sourceDataName)throw new Error('sourceDataName disagrees with query connection');
  return {kind:'query-table-extension',tablePart:query.sourcePart,connectionId:query.connectionId,sourceDataName,
    clipped:flag(ext,'clipped'),drillThrough:flag(ext,'drillThrough')};
}
function sourceConnection(root:Element,cache:Cache,advanced:Advanced,connections:Map<number,Connection>,workbook:string){
  const source=child(root,'cacheSource');
  const ext=source&&hosted(source,x14,'sourceConnection','{F057638F-6D5F-4E77-A914-E7F072B9BCA8}');
  if(!ext)return;
  structure(ext,['name'],[]);
  const name=string(ext,'name',65535);
  const connection=cache.source.connectionId===undefined?undefined:connections.get(cache.source.connectionId);
  if(!connection||connection.name!==name)throw new Error('sourceConnection does not identify the cache connection');
  const slicer=cache.extensionCacheId!==undefined&&advanced.pivotLinks.slicers.some(link=>
    link.kind==='olap'&&link.extensionCacheId===cache.extensionCacheId);
  const report=cache.cacheId!==undefined&&advanced.pivotTables.some(table=>
    table.sourcePart===workbook&&table.cacheId===cache.cacheId);
  if(!slicer&&!report)throw new Error('sourceConnection requires an OLAP slicer or non-worksheet report');
  return {kind:'pivot-source-connection',connectionId:connection.id,name,cacheId:cache.cacheId,
    extensionCacheId:cache.extensionCacheId,olapSlicer:slicer,workbookReport:report};
}

export function inspectSourceExtensions(entries:Archive,graph:Graph,profile:Profile,workbook:string,
  advanced:Advanced,namespaces:ReadonlySet<string>,root:Element):SourceExtensions|undefined{
  const items:Record[]=[],issues:Issue[]=[],connections=new Map<number,Connection>();
  const inspect=(partPath:string,relationshipId:string,collect:()=>Array<SourceFeature|undefined>)=>{
    try{
      for(const feature of collect())if(feature)items.push({...feature,partPath,relationshipId});
    }catch(error){
      issues.push({partPath,relationshipId,severity:'error',reason:error instanceof Error?error.message:'invalid source extension'});
    }
  };
  const sml=profile.spreadsheetml;
  inspect(workbook,'',()=>workbookSettings(root));
  if(namespaces.has(pivotAutoRefresh)||namespaces.has(pivotDataSourceClean)||advanced.pivotCacheDefinitions.some(c=>!c.partPath.endsWith('.xml')))
    for(const cache of advanced.pivotCacheDefinitions)inspect(cache.partPath,cache.relationshipId,()=>[
      pivotRefreshSettings(entries,cache.partPath,cache.cacheId)]);
  if(!workbook.endsWith('.xml')||[x14,x15,x15ac,ns.spreadsheetRevision2014,externalPr].some(n=>namespaces.has(n)))
    inspect(workbook,'',()=>workbookProperties(workbookRoot(entries,workbook,sml),reason=>{
      issues.push({partPath:workbook,relationshipId:'',reason,severity:'ignored'});
    }));
  if(namespaces.has(x14)||namespaces.has(x15)||advanced.pivotCacheDefinitions.length||[...entries.keys()].some(p=>!p.endsWith('.xml')&&!p.endsWith('.rels'))){
    const links=graph.relationshipSets.find(set=>set.sourcePart===workbook)?.relationships??[];
    for(const rel of links){
      if(rel.type!==profile.documentRelationships+'/connections'||rel.targetMode!=='Internal')continue;
      inspect(rel.resolvedTarget,rel.id,()=>{
        const root=xmlRoot(entries,rel.resolvedTarget,sml,'connections');
        return children(root,sml,'connection').flatMap(node=>{
          const id=uint(node,'id'),type=uint(node,'type','',0);
          const extension=readConnection15(node,type,id);
          const current={id,name:string(node,'name'),olap:!!child(node,'olapPr'),...optionalField('model', extension?.model)};
          if(!flag(node,'deleted'))connections.set(id,current);
          return [readConnection14(node,type,current,advanced.pivotCacheDefinitions),extension];
        });
      });
    }
    for(const query of advanced.queryTables)inspect(query.partPath,query.relationshipId,()=>[
      queryExtension(xmlRoot(entries,query.partPath,sml,'queryTable'),query,connections)]);
    for(const cache of advanced.pivotCacheDefinitions)inspect(cache.partPath,cache.relationshipId,()=>{
      const definition=xmlRoot(entries,cache.partPath,sml,'pivotCacheDefinition');
      return [sourceConnection(definition,cache,advanced,connections,workbook),
        ...cachedUniqueNames(definition,cache.cacheId,connections)];
    });
  }
  inspect(workbook,'',()=>workbookDataModel(root,connections));
  return items.length||issues.length?{items,issues}:undefined;
}
