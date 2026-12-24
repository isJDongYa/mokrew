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
import { ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { OOXML_NAMESPACE as xml } from '@mokrew/document/opc/ooxml/namespaces';
import { attr, children, flag, structure, text, type Element } from './linkedExtension.js';
import { child, string, uint, x15 } from './sourceExtensionHost.js';

// [MS-XLSX] §§2.2.4.5–6, 2.6.94–96, 156, 223–226.
// Only the first three settings have allocated Ext URIs in §§2.2.4.5–6.
export const layoutNamespace='http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout';
const future='http://schemas.microsoft.com/office/spreadsheetml/2020/pivotNov2020';
const versions='http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo';
export const settingIds={
  pivotTableUISettings:'{E67621CE-5B39-4880-91FE-76760E9C1902}',
  pivotFilter:'{0605FD5F-26C8-4AEB-8148-2DB25E43C511}',
  pivotTableDefinition16:'{747A6164-185A-40DC-8AA5-F01512510D54}',
};
const byId=new Map(Object.entries(settingIds).map(([k,v])=>[v,k]));
const definitions={
  pivotTableUISettings:x15, pivotFilter:x15, pivotTableDefinition16:layoutNamespace,
  implicitMeasureSupport:future, dataFieldFutureData:future, ignorableAfterVersion:future,
  cacheVersionInfo:versions, pivotVersionInfo:versions,
};
type Role=keyof typeof definitions;
type Version={supported?:number;created?:number};
type Setting={role:Role;ns:string;index:number;owner:string;uri:string;[k:string]:unknown};
type Cache={cacheId?:number;cacheIdVersion?:Version;source:{kind:string;connectionId?:number}};
function fail(why:string):never {throw new Error('XLSX PivotTable settings: '+why)}
const isRole=(name:string):name is Role=>Object.hasOwn(definitions,name);
const known=(e:Element)=>isRole(e.name.localName)&&
  definitions[e.name.localName]===e.name.namespaceUri;
const reserved=new Set([...byId.keys(),
  '{962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2}','{44433962-1CF7-4059-B4EE-95C3D5FFCF73}',
  '{C510F80B-63DE-4267-81D5-13C33094786E}','{725AE2AE-9491-48BE-B2B4-4EB974FC3084}',
  '{5DA0FC9A-693D-419C-AD59-312A39285967}','{ABF5C744-AB39-4B91-8756-CFA1BBC848D5}',
  '{E15A36E0-9728-4E99-A89B-3F7291B0FE68}','{2946ED86-A175-432A-8AC1-64E0C546D7DE}',
  '{63CAB8AC-B538-458D-9797-405883B0398D}','{F1805F06-0CD304483-9156-8803C3D141DF}',
  '{8CF416AD-EC4C-4ABA-99F5-12A058AE0983}','{B97F6D7D-B522-45F9-BDA1-12C45D357490}']);
const local=(node:Element,key:string)=>children(node,node.name.namespaceUri,key);
function byte(e:Element,key:string,def?:number){
  const value=uint(e,key,'',def);
  if(value>255)fail('invalid '+key+' unsignedByte');
  return value;
}
function scalar(e:Element) {
  if(children(e).length||e.attributes.some(a=>a.name.namespaceUri!==xml.xmlns))fail('invalid '+e.name.localName+' content');
  return text(e);
}
function featureList(e:Element,last:string) {
  if(text(e).trim()||e.attributes.some(a=>a.name.namespaceUri!==xml.xmlns))fail('invalid '+e.name.localName);
  const requiredFeature:string[]=[],history:string[]=[];
  for(const f of children(e)){
    if(f.name.namespaceUri!==versions)fail('invalid version feature namespace');
    if(f.name.localName==='requiredFeature'&&!history.length)requiredFeature.push(scalar(f));
    else if(f.name.localName===last)history.push(scalar(f));
    else fail('invalid version feature name or order');
  }
  // Strings are producer-defined. Without a recognized capability mapping,
  // a required feature is unresolved, while a history entry is informative.
  return {requiredFeature,[last]:history,blocked:requiredFeature.length>0};
}
function uiSettings(e:Element) {
  structure(e,['sourceDataName','relNeededHidden'],['activeTabTopLevelEntity','extLst'],'activeTabTopLevelEntity');
  const entities=local(e,'activeTabTopLevelEntity').map(entity=>{
    structure(entity,['name','type'],[]);
    // The §5.3 schema defaults omitted types to dimension (0). Resolve
    // that default against the report's own model before accepting it.
    const type=uint(entity,'type','',0),name=attr(entity,'name');
    if(type>1||!name?.trim())fail('invalid field list entity type or name');
    return {type,name,...(attr(entity,'type')===undefined&&{typeDefaulted:true})};
  });
  const sourceDataName=attr(e,'sourceDataName')===undefined?undefined:string(e,'sourceDataName');
  return {sourceDataName,entities,relNeededHidden:flag(e,'relNeededHidden')};
}
export const layoutDefaults=['EnabledSubtotalsDefault','SubtotalsOnTopDefault','InsertBlankRowDefault'];
function layout(e:Element){
  structure(e,layoutDefaults,[]);
  return Object.fromEntries(layoutDefaults.map((key,i)=>[key,attr(e,key)===undefined?i!==2:flag(e,key)]));
}

// The enumeration in §2.6.95 includes percent and sum, but excludes
// yesterday and yearToDate, despite the latter being date filters in SML.
const wholeDay=new Set([
  'dateBetween','dateEqual','dateNewerThan','dateNewerThanOrEqual','dateNotBetween','dateNotEqual','dateOlderThan','dateOlderThanOrEqual',
  'lastMonth','lastQuarter','lastWeek','lastYear','nextMonth','nextQuarter','nextWeek','nextYear','percent','sum',
  'thisMonth','thisQuarter','thisWeek','thisYear','today','tomorrow',
  ...Array.from({length:12},(_,i)=>'M'+(i+1)), 'Q1','Q2','Q3','Q4',
]);
const types=new Set([...wholeDay,'unknown','count','yesterday','yearToDate',
  'captionBeginsWith','captionNotBeginsWith','captionEndsWith','captionNotEndsWith','captionContains','captionNotContains',
  ...['caption','value'].flatMap(k=>['Equal','NotEqual','GreaterThan','GreaterThanOrEqual','LessThan',
    'LessThanOrEqual','Between','NotBetween'].map(s=>k+s))]);
function filter(e:Element,owner:Element,count:number) {
  structure(e,['useWholeDay'],[]);
  const id=uint(owner,'id'),field=uint(owner,'fld'),type=attr(owner,'type');
  if(!type||!types.has(type)||field>=count||!child(owner,'autoFilter'))fail('invalid filter field, type or autoFilter');
  if(attr(e,'useWholeDay')===undefined)fail('missing useWholeDay');
  const useWholeDay=flag(e,'useWholeDay'),wholeDayEligible=wholeDay.has(type);
  if(useWholeDay&&!wholeDayEligible)fail('useWholeDay forbidden for '+type);
  return {id,field,type,useWholeDay,wholeDayEligible};
}
function versionGate(e:Element,cacheVersion:Version|undefined){
  structure(e,['version'],[]);
  const version=byte(e,'version');
  const {supported,created}=cacheVersion??{};
  // §2.4.94 compares with a complex type without identifying a member.
  // Retain the parent when either threshold is unavailable or disagrees.
  const resolved=created!==undefined&&supported!==undefined&&(created>=version)===(supported>=version);
  return {version,supported,created,resolved,ignored:resolved&&created>=version};
}

export function versionSettings(root:Element,cacheVersion?:Version){
  const sml=root.name.namespaceUri,cache=root.name.localName==='pivotCacheDefinition';
  const records:Setting[]=[],ignoredFields=new Set<number>(),futureFields=new Map<number,number>();
  const fields=child(root,cache?'cacheFields':'pivotFields');
  const count=fields?local(fields,cache?'cacheField':'pivotField').length:0;
  const hosts=cache?['cacheField','cacheHierarchy']:['pivotField','pivotHierarchy','dataField','filter'];
  const staged=[{node:root,owner:root.name.localName,index:0}];
  while(staged.length){
    const nextItem=staged.pop();
    if (!nextItem) break;
    const {node,owner,index}=nextItem;
    const seen=new Set<Role>();
    for(const item of children(node)){
      if(known(item))fail('unwrapped '+item.name.localName);
      if(item.name.namespaceUri!==sml)continue;
      if(item.name.localName!=='extLst'){
        if(!item.children.length||['items','rowItems','colItems','sharedItems','groupItems'].includes(item.name.localName))continue;
        const list=children(item);
        const group=hosts.find(name=>(name.endsWith('Hierarchy')?name.slice(0,-1)+'ies':name+'s')===item.name.localName);
        if(node===root&&group){
          let i=0;
          for(const value of list){
            if(known(value))fail('unwrapped '+value.name.localName);
            if(value.name.namespaceUri===sml&&value.name.localName===group){
              if(value.children.length)staged.push({node:value,owner:group,index:i});
              i++;
            }
          }
        }else staged.push({node:item,owner:'',index:0});
        continue;
      }
      for(const ext of children(item)){
        if(known(ext))fail('missing ext wrapper');
        const elements=children(ext),uri=attr(ext,'uri')?.trim()??'',id=uri.toUpperCase();
        const e=elements.find(known);
        if(!e){
          if(byId.has(id))fail('incorrect '+byId.get(id)+' QName');
          continue;
        }
        const role=e.name.localName;
        if(!isRole(role))fail('unknown '+role);
        const expected=byId.get(id);
        if(!owner||seen.has(role)||!uri||local(node,'extLst').length!==1||ext.name.localName!=='ext'||
          ext.name.namespaceUri!==sml||elements.length!==1||text(ext).trim()||
          (Object.hasOwn(settingIds,role)?role!==expected:reserved.has(id)))fail('invalid '+role+' host, URI or duplicate');
        seen.add(role);
        const add=(parent:string,values:object)=>{
          if(owner!==parent)fail('invalid '+role+' owner');
          records.push(Object.freeze({role,ns:e.name.namespaceUri,owner,index,uri,...values}));
        };
        switch(role){
          case 'pivotTableUISettings':add('pivotTableDefinition',uiSettings(e));break;
          case 'pivotTableDefinition16':add('pivotTableDefinition',layout(e));break;
          case 'pivotFilter':add('filter',filter(e,node,count));break;
          case 'cacheVersionInfo':add('pivotCacheDefinition',featureList(e,'lastRefreshFeature'));break;
          case 'pivotVersionInfo':add('pivotTableDefinition',featureList(e,'lastUpdateFeature'));break;
          case 'implicitMeasureSupport':{
            const value=scalar(e).replace(/^[\t\r\n ]+|[\t\r\n ]+$/gu,'');
            if(!['true','1','false','0'].includes(value))fail('invalid implicitMeasureSupport boolean');
            const source=child(root,'cacheSource');
            if(!source||attr(source,'type')!=='external'||!uint(source,'connectionId'))fail('missing implicitMeasureSupport connection');
            add('pivotCacheDefinition',{implicitMeasureSupport:value==='true'||value==='1',connectionId:uint(source,'connectionId')});
            break;
          }
          case 'dataFieldFutureData':{
            structure(e,['version','sourceField'],[]);
            const version=byte(e,'version'),sourceField=uint(e,'sourceField'),updated=byte(root,'updatedVersion',0);
            if(sourceField>=count)fail('future sourceField out of range');
            if(updated>=version)futureFields.set(index,sourceField);
            add('dataField',{version,sourceField,updated,active:updated>=version});
            break;
          }
          case 'ignorableAfterVersion':{
            if(!hosts.includes(owner))fail('invalid ignorableAfterVersion owner');
            const gate=versionGate(e,cacheVersion);
            if(gate.ignored&&owner==='pivotField')ignoredFields.add(index);
            add(owner,gate);
            break;
          }
        }
      }
    }
  }
  return {records,ignoredFields,futureFields};
}

type Metadata={fieldExtensions?:readonly {role:string;blocked?:unknown;ignored?:unknown}[]};
export function reportBlocked(report:Metadata){
  return report.fieldExtensions?.some(s=>s.role==='pivotVersionInfo'&&s.blocked)??false;
}
export function cacheBlocked(cache:Metadata){
  return cache.fieldExtensions?.some(s=>s.role==='cacheVersionInfo'&&s.blocked)??false;
}
export function unsupportedRefresh(report:Metadata){
  return report.fieldExtensions?.some(s=>s.role==='dataFieldFutureData'||s.role==='pivotFilter'||
    s.role==='ignorableAfterVersion'||s.role==='pivotVersionInfo'&&s.blocked)??false;
}
type Owner={cacheId?:number;name?:string;partPath:string;fieldExtensions?:readonly {role:string;sourceDataName?:string;entities?:readonly {name:string;type:number;typeDefaulted?:boolean}[];wholeDayEligible?:boolean;useWholeDay?:boolean}[]};
// Apply the schema default only when there is evidence for an actual
// dimension in the bound cache. Do this during AST construction so an
// unresolved default can never appear as a trusted name in an Agent read.
export function validateDefaultedEntities(tables:readonly Owner[],caches:readonly (Owner&Cache)[],
    load:(path:string)=>Element){
  const namesByPart=new Map<string,Set<string>>();
  function names(path:string){
    const existing=namesByPart.get(path);
    if(existing)return existing;
    const cache=load(path),result=new Set<string>();
    for(const list of local(cache,'dimensions'))for(const d of local(list,'dimension')){
      const name=attr(d,'uniqueName');
      if(name)result.add(name);
    }
    // A model table with measures need not have a separate dimension.
    for(const list of local(cache,'measureGroups'))for(const group of local(list,'measureGroup')){
      const name=attr(group,'name');
      if(name)result.add('['+name.replaceAll(']',']]')+']');
    }
    namesByPart.set(path,result);
    return result;
  }
  for(const table of tables)for(const item of table.fieldExtensions??[]){
    if(item.role!=='pivotTableUISettings')continue;
    for(const entity of item.entities??[]){
      if(!entity.typeDefaulted)continue;
      const bound=caches.filter(c=>c.cacheId===table.cacheId);
      if(bound.length!==1||bound[0]?.source.kind!=='external'||!names(bound[0].partPath).has(entity.name))
        fail('missing field list entity type without a matching model dimension');
    }
  }
}

export function validateVersionLinks(tables:readonly Owner[],caches:readonly (Owner&Cache)[],
    context:{connections:()=>Element|undefined;tableNames:()=>Set<string>;timelines:readonly {references:readonly {name?:string}[]}[]}){
  let names:Set<string>|undefined;
  let connections:Map<number,string>|undefined;
  for(const table of tables){
    for(const e of table.fieldExtensions??[]){
      if(e.role==='pivotFilter'&&e.wholeDayEligible&&!e.useWholeDay&&context.timelines.some(t=>t.references.some(
        r=>r.name?.toUpperCase()===table.name?.toUpperCase())))fail('timeline requires useWholeDay');
      if(e.role!=='pivotTableUISettings')continue;
      const key=table.cacheId;
      const cache=caches.find(c=>c.cacheId===key);
      for(const entity of e.entities??[]){
        if(entity.type===1){
          names??=context.tableNames();
          if(!names.has(entity.name.toUpperCase()))fail('missing field list table');
        }else if(cache?.source.kind!=='external'||!/^(\[(?:[^\]]|\]\])+\])(\.\[(?:[^\]]|\]\])+\])*$/u.test(entity.name)){
          fail('invalid MDX dimension name or data source');
        }
      }
      if(e.sourceDataName===undefined)continue;
      if(!connections){
        connections=new Map<number,string>();
        const root=context.connections();
        if(root)for(const c of local(root,'connection')){
          if(!flag(c,'deleted'))connections.set(uint(c,'id'),string(c,'name'));
        }
      }
      if(!cache?.source.connectionId||connections.get(cache.source.connectionId)!==e.sourceDataName)
        fail('primary connection name mismatch');
    }
  }
}

type Options={layoutDefaults?:{enabledSubtotals?:boolean;subtotalsOnTop?:boolean;insertBlankRow?:boolean};relNeededHidden?:boolean};
// Update only the requested defaults. Do not replace an existing extension,
// its prefix declarations, field list entries or future extension children.
export function setPivotViewOptions(root:Element,options:Options){
  const ns=root.name.namespaceUri,prefix=root.name.prefix;
  function create(parent:Element,key:string,pre=prefix,uri=ns):Element{
    const element=ooxmlElement(ooxmlName(pre,key,uri));
    parent.children.push(element);
    return element;
  }
  function patch(role:'pivotTableDefinition16'|'pivotTableUISettings',update:Record<string,unknown>) {
    const values=Object.entries(update).filter(([,v])=>v!==undefined);
    if(!values.length||values.some(([,v])=>typeof v!=='boolean'))fail('invalid '+role+' options');
    const list=child(root,'extLst')??create(root,'extLst');
    const uri=definitions[role],id=settingIds[role];
    const ext=local(list,'ext').find(e=>attr(e,'uri')?.trim().toUpperCase()===id);
    let payload=ext&&child(ext,role,uri);
    if(!payload){
      if(ext)fail('invalid '+role+' extension');
      const wrapper=create(list,'ext');
      setOoxmlAttribute(wrapper,ooxmlName('','uri',''),id);
      payload=create(wrapper,role,role==='pivotTableUISettings'?'x15':'x16',uri);
      setOoxmlAttribute(payload,ooxmlName('xmlns',payload.name.prefix,xml.xmlns),uri);
    }
    for(const [key,value] of values)setOoxmlAttribute(payload,ooxmlName('',key,''),value?'1':'0');
  }
  if(options.relNeededHidden!==undefined)patch('pivotTableUISettings',{relNeededHidden:options.relNeededHidden});
  const input=options.layoutDefaults;
  if(input!==undefined){
    if(!input||typeof input!=='object'||Object.keys(input).some(k=>!['enabledSubtotals','subtotalsOnTop','insertBlankRow'].includes(k)))
      fail('invalid layout defaults');
    patch('pivotTableDefinition16',{EnabledSubtotalsDefault:input.enabledSubtotals,
      SubtotalsOnTopDefault:input.subtotalsOnTop,InsertBlankRowDefault:input.insertBlankRow});
  }
}
