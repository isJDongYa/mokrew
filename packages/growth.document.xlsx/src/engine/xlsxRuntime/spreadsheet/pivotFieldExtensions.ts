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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { isList } from './array.js';
import { attr,children,flag,structure,text,type Element } from './linkedExtension.js';
import { child,string,uint,x14,x15 } from './sourceExtensionHost.js';
import { versionSettings } from './pivotVersionSettings.js';
import { parsePivotView } from './pivotViewProperties.js';

// [MS-XLSX] §§2.2.4.5–6. A field's extLst may contain both generations.
// Inspect only a directly hosted declaration. Do not traverse vendor payloads.
const guids={
  calculatedMember:['0C70D0D5-359C-4A49-802D-23BBF952B5CE','57DEB092-E4DC-418E-9C9A-C0C97F8552CB'],
  cacheHierarchy:['8CF416AD-EC4C-4ABA-99F5-12A058AE0983','B97F6D7D-B522-45F9-BDA1-12C45D357490'],
  cacheField:['63CAB8AC-B538-458D-9797-405883B0398D'],
  pivotField:['2946ED86-A175-432A-8AC1-64E0C546D7DE'],
  pivotHierarchy:['F1805F06-0CD304483-9156-8803C3D141DF'],
  dataField:['E15A36E0-9728-4E99-A89B-3F7291B0FE68','E15A36E0-9728-4E99-A89B-3F7291B0FE68'],
  pivotTableDefinition:['962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2'],
};
type Role=keyof typeof guids;
type Feature={
  pivotShowAs?:string; role:string; ns:string; index:number;
  EnabledSubtotalsDefault?:boolean; SubtotalsOnTopDefault?:boolean; InsertBlankRowDefault?:boolean; fillDownLabelsDefault?:boolean;
  requiredFeature?:readonly string[]; lastRefreshFeature?:readonly string[]; lastUpdateFeature?:readonly string[];
  entities?:readonly {name:string;type:number;typeDefaulted?:boolean}[];
  tupleSet?:ReturnType<typeof setTuples>;
  [k:string]:unknown;
  formats?:readonly {id:string;priority?:number}[];
};
const isRole=(name:string):name is Role=>Object.hasOwn(guids,name);
const known=(e:Element)=>isRole(e.name.localName)&&
  (e.name.namespaceUri===x14 || e.name.namespaceUri===x15 && guids[e.name.localName][1]!==undefined);
function fail(why:string):never{throw new Error('XLSX PivotTable extension: '+why)}
const nsChildren=(node:Element,name:string)=>children(node,node.name.namespaceUri,name);
function members(root:Element,role:Role){
  if(role==='pivotTableDefinition')return [root];
  const container=child(root,role==='cacheHierarchy'?'cacheHierarchies':role==='pivotHierarchy'?'pivotHierarchies':role+'s');
  return container?nsChildren(container,role):[];
}
function parseFields(root:Element,roles:Role[],parse:(row:Feature,owner:Element,node:Element)=>object) {
  const rows:Feature[]=[];
  const accepted=new Set<Element>();
  for(const role of roles)for(const [index,owner] of members(root,role).entries()){
    const list=child(owner,'extLst');
    if(!list)continue;
    const seen=new Set<string>();
    for(const ext of nsChildren(list,'ext')){
      const all=children(ext);
      if(!all.some(known)){
        if(guids[role].some(id=>attr(ext,'uri')?.trim().toUpperCase()==='{'+id+'}'))fail('incorrect '+role+' QName');
        continue;
      }
      const node=itemAt(all, 0),ns=node.name.namespaceUri;
      const guid=guids[role][ns===x14?0:1];
      if(all.length!==1 || node.name.localName!==role || seen.has(ns) || !guid ||
         attr(ext,'uri')?.trim().toUpperCase()!=='{'+guid+'}' || text(ext).trim())fail('invalid '+role+' host, URI or duplicate');
      seen.add(ns);accepted.add(node);
      const metadata={role,ns,index};
      rows.push(Object.freeze({...metadata,...parse(metadata,owner,node)}));
    }
  }
  // This also detects a valid QName attached to a different SML owner.
  const walk=[root],sml=root.name.namespaceUri;
  while(walk.length){
    const next=walk.pop();
    if (!next) break;
    for(const e of children(next)){
      if(known(e)&&!accepted.has(e))fail('misplaced '+e.name.localName);
      if(e.name.namespaceUri===sml&&e.children.length&&!['sharedItems','groupItems','items'].includes(e.name.localName))walk.push(e);
    }
  }
  return rows;
}
const optional=(node:Element,key:string,n=65535)=>attr(node,key)===undefined?undefined:string(node,key,n);
const bool=(e:Element,key:string,def=false)=>attr(e,key)===undefined?def:flag(e,key);
function integer(e:Element,key:string,min:number,max:number) {
  const value=attr(e,key)?.trim(),n=Number(value);
  if(!value||!/^[+-]?\d+$/u.test(value)||n<min||n>max||n>2147483647)fail('invalid '+key);
  return n;
}
function setTuples(node:Element) {
  structure(node,['columnCount','rowCount'],['headers','rows']);
  const columns=uint(node,'columnCount','',1),count=uint(node,'rowCount','',1);
  const h=child(node,'headers'),r=child(node,'rows');
  if(!columns||!count||columns*count>3000||!h||!r)fail('tupleSet dimensions');
  structure(h,[],['header'],'header');
  structure(r,[],['row'],'row');
  if(children(h).length!==columns||children(r).length!==count)fail('tupleSet count mismatch');
  const headers=children(h).map(item=>{
    structure(item,['uniqueName','hierarchyName'],[]);
    return {uniqueName:optional(item,'uniqueName'),hierarchyName:optional(item,'hierarchyName')};
  });
  const rows=children(r).map(row=>{
    structure(row,[],['rowItem'],'rowItem');
    if(children(row).length!==columns)fail('tupleSet row width');
    return children(row).map(item=>{
      structure(item,['u','d'],[]);
      return {uniqueName:optional(item,'u'),caption:optional(item,'d')};
    });
  });
  return {headers,rows};
}
function calculated(owner:Element,e:Element) {
  const name=string(owner,'name');
  if(e.name.namespaceUri===x15){
    structure(e,['measureGroup','numberFormat','measure'],[]);
    const numberFormat=attr(e,'numberFormat')??'default';
    if(!['default','number','percent'].includes(numberFormat))fail('invalid calculated member numberFormat');
    return {name,measure:flag(e,'measure'),measureGroup:attr(e,'measureGroup')===undefined?undefined:string(e,'measureGroup'),numberFormat};
  }
  const set=flag(owner,'set'),options=['displayFolder','flattenHierarchies','dynamicSet','hierarchizeDistinct'];
  structure(e,[...options,'mdxLong'],['tupleSet']);
  if(!set&&options.some(k=>attr(e,k)!==undefined))fail('named set attributes on non-set');
  const mdxLong=optional(e,'mdxLong',1073741822);
  if(mdxLong&&([...mdxLong.slice(0,65536)].length<=32767||string(owner,'mdx')!==' '))fail('mdxLong length or placeholder');
  const tuple=child(e,'tupleSet');
  return {name,set,displayFolder:optional(e,'displayFolder'),flattenHierarchies:bool(e,'flattenHierarchies',true),
    hierarchizeDistinct:bool(e,'hierarchizeDistinct',true),dynamicSet:flag(e,'dynamicSet'),mdxLong,
    ...(tuple&&{tupleSet:setTuples(tuple)})};
}
function hierarchy(owner:Element,e:Element,total:number) {
  const uniqueName=string(owner,'uniqueName');
  if(e.name.namespaceUri===x15){
    structure(e,['aggregatedColumn'],[]);
    if(!flag(owner,'measure'))fail('aggregatedColumn requires a measure');
    return {uniqueName,aggregatedColumn:integer(e,'aggregatedColumn',-1,total-1)};
  }
  structure(e,['flattenHierarchies','hierarchizeDistinct','measuresSet','ignore'],['setLevels']);
  const ignore=flag(e,'ignore'),flattenHierarchies=bool(e,'flattenHierarchies',true);
  const hierarchizeDistinct=bool(e,'hierarchizeDistinct',true),measuresSet=flag(e,'measuresSet');
  if(ignore){
    // §2.6.24 gives set=true for named sets and explicitly set=false for
    // the discarded DummyN entries. The latter are duplicate measures.
    if(flattenHierarchies||hierarchizeDistinct||measuresSet||!flag(owner,'measure')||uint(owner,'count')||
      ['set','attribute','measures','oneField','time','keyAttribute','hidden'].some(k=>flag(owner,k))||
      ['memberValueDatatype','unbalanced','unbalancedGroup','parentSet','dimensionUniqueName','defaultMemberUniqueName',
        'allUniqueName','allCaption','displayFolder','measureGroup'].some(k=>attr(owner,k)!==undefined))fail('invalid discarded cache hierarchy');
  }else if(!flag(owner,'set'))fail('cacheHierarchy must be a named set');
  const group=child(e,'setLevels');
  const setLevels:number[]=[];
  if(group){
    structure(group,['count'],['setLevel'],'setLevel');
    for(const node of children(group)){
      structure(node,['hierarchy'],[]);
      setLevels.push(integer(node,'hierarchy',-2,total-1));
    }
    if(!setLevels.length||uint(group,'count','',setLevels.length)!==setLevels.length)fail('setLevels count');
  }
  return {uniqueName,ignore,flattenHierarchies,hierarchizeDistinct,measuresSet,setLevels};
}

export function cacheFieldProperties(root:Element,cacheVersion?:Parameters<typeof versionSettings>[1]) {
  const hierarchies=members(root,'cacheHierarchy');
  const rows=parseFields(root,['cacheHierarchy','calculatedMember','cacheField'],(row,owner,node)=>{
    if(row.role==='calculatedMember')return calculated(owner,node);
    if(row.role==='cacheHierarchy')return hierarchy(owner,node,hierarchies.length);
    structure(node,['ignore'],[]);
    if(!flag(node,'ignore')||uint(owner,'level')!==32767||uint(owner,'numFmtId','',0)!==0||
       ['caption','databaseField','formula','mappingCount','memberPropertyField','propertyName','serverField','sqlType','uniqueList']
         .some(key=>attr(owner,key)!==undefined)||children(owner).some(n=>n.name.localName!=='extLst'))fail('invalid discarded cacheField');
    return {ignore:true,hierarchy:uint(owner,'hierarchy')};
  });
  for(const row of versionSettings(root,cacheVersion).records)rows.push(row);
  if(!rows.length)return {};
  const sets=new Map(rows.filter(r=>r.role==='calculatedMember'&&r.set).map(r=>[r.name,r]));
  const hidden=rows.filter(r=>r.role==='cacheHierarchy'&&r.ignore);
  hidden.forEach((row,i)=>{
    if(row.index!==hierarchies.length-hidden.length+i||row.uniqueName!=='Dummy'+i)fail('discarded cache hierarchy name or order');
  });
  for(const row of rows){
    if(row.role!=='cacheHierarchy'||row.ns!==x14||row.ignore)continue;
    const member=sets.get(row.uniqueName);
    if(member&&['flattenHierarchies','hierarchizeDistinct'].some(key=>row[key]!==member[key]))fail('named set options mismatch');
  }
  return {fieldExtensions:Object.freeze(rows)};
}

const displays=['percentOfParent','percentOfParentRow','percentOfParentCol','percentOfRunningTotal','rankAscending','rankDescending'];
function assertDiscarded(owner:Element,role:Role) {
  if(role==='pivotHierarchy'){
    if(!flag(owner,'dragToData')||!flag(owner,'includeNewItemsInFilter')||
        ['dragOff','dragToCol','dragToPage','dragToRow'].some(k=>bool(owner,k,true))||
        ['caption','multipleItemSelectionAllowed','outline','showInFieldList','subtotalTop'].some(k=>attr(owner,k)!==undefined)||
        children(owner).some(n=>n.name.localName!=='extLst'))fail('invalid discarded pivotHierarchy');
  }else{
    // §2.6.31 calls itemPageCount "false"; SML defines it as unsignedInt.
    const off=['compact','defaultSubtotal','dragOff','dragToCol','dragToData','dragToPage','dragToRow',
      'outline','showAll','subtotalTop','topAutoShow'];
    const on=['dataField','includeNewItemsInFilter'];
    const allowed=new Set([...on,...off,'itemPageCount']);
    if(owner.attributes.some(({name:n})=>!n.namespaceUri&&!allowed.has(n.localName))||
       off.some(k=>bool(owner,k,true))||on.some(k=>!flag(owner,k))||uint(owner,'itemPageCount')!==0)
      fail('invalid discarded pivotField');
  }
}
export function reportFieldProperties(root:Element,nonWorksheet=false,cacheVersion?:Parameters<typeof versionSettings>[1]) {
  const names=new Set<string>();
  const fieldCount=members(root,'pivotField').length;
  const rows=parseFields(root,['pivotTableDefinition','pivotField','dataField','pivotHierarchy'],(row,owner,node)=>{
    const {role}=row;
    if(role==='pivotTableDefinition'){
      if(nonWorksheet&&(flag(node,'enableEdit')||children(node).some(n=>n.name.namespaceUri===x14&&
        ['pivotEdits','pivotChanges','conditionalFormats'].includes(n.name.localName))))fail('editing or conditional formats are forbidden on non-worksheet reports');
      return parsePivotView(node);
    }
    if(role==='pivotField'||role==='pivotHierarchy'){
      structure(node,role==='pivotField'?['fillDownLabels','ignore']:['ignore'],[]);
      const ignore=flag(node,'ignore');
      if(ignore)assertDiscarded(owner,role);
      if(role==='pivotHierarchy'){
        if(!ignore)fail('pivotHierarchy requires ignore');
        return {ignore};
      }
      const fillDownLabels=flag(node,'fillDownLabels');
      const eligible=['axisRow','axisCol'].includes(attr(owner,'axis')??'')&&
        !(bool(owner,'compact',true)&&bool(owner,'outline',true));
      return {fillDownLabels,ignore,repeatLabels:fillDownLabels&&eligible&&!ignore};
    }
    const field=uint(owner,'fld');
    if(row.ns===x15){
      structure(node,['isCountDistinct'],[]);
      return {field,isCountDistinct:flag(node,'isCountDistinct')};
    }
    structure(node,['pivotShowAs','sourceField','uniqueName'],[]);
    const pivotShowAs=attr(node,'pivotShowAs'),uniqueName=optional(node,'uniqueName');
    if(pivotShowAs!==undefined){
      if(!displays.includes(pivotShowAs)||attr(owner,'showDataAs')!==undefined)fail('invalid or conflicting pivotShowAs');
      if(!['percentOfParentRow','percentOfParentCol'].includes(pivotShowAs))integer(owner,'baseField',0,fieldCount-1);
    }
    if(uniqueName!==undefined){
      if(names.has(uniqueName))fail('duplicate dataField uniqueName');
      names.add(uniqueName);
    }
    const sourceField=attr(node,'sourceField')===undefined?undefined:uint(node,'sourceField');
    if(sourceField!==undefined&&(sourceField>=fieldCount||sourceField===field))fail('dataField sourceField out of bounds');
    return {field,pivotShowAs,sourceField,uniqueName};
  });
  const {records,ignoredFields,futureFields}=versionSettings(root,cacheVersion);
  for(const record of records)rows.push(record);
  const byIndex=(role:Role,ns:string)=>new Map(rows.filter(r=>r.role===role&&r.ns===ns).map(r=>[r.index,r]));
  return {ignoredFields,futureFields,fields:byIndex('pivotField',x14),data:byIndex('dataField',x14),counts:byIndex('dataField',x15),
    ...(rows.length&&{fieldExtensions:Object.freeze(rows)})};
}

type Owner={partPath:string;cacheId?:number;fieldExtensions?:readonly Feature[]};
type Table=Owner&{sourcePart:string;dataFields:readonly {field:number}[]};
type Cache=Owner&{source:{kind:string;connectionId?:number}};
export function validateFieldLinks(caches:readonly Cache[],tables:readonly Table[],read:(part:string)=>Element,olapConnections:ReadonlySet<number>) {
  const consumed=new Set<Feature>();
  const byId=new Map(caches.map(c=>[c.cacheId,c]));
  for(const table of tables){
    const cache=byId.get(table.cacheId);
    if(!cache)continue;
    const sheet=table.fieldExtensions??[];
    const declared=cache.fieldExtensions??[];
    const uses=new Set<number>();
    const olap=cache.source.kind==='external'&&cache.source.connectionId!==undefined&&olapConnections.has(cache.source.connectionId);
    for(const row of sheet){
      if(row.role==='pivotTableDefinition'&&row.formats)checkConditional(read(table.sourcePart),row.formats);
      if(row.role!=='dataField'||typeof row.sourceField!=='number')continue;
      if(!olap)fail('sourceField requires OLAP');
      const field=sheet.find(r=>r.role==='pivotField'&&r.index===row.field&&r.ignore);
      const mapped=declared.find(r=>r.role==='cacheField'&&r.index===row.field&&r.ignore);
      const hierarchy=declared.find(r=>r.role==='cacheHierarchy'&&r.index===mapped?.hierarchy&&r.ignore);
      const view=sheet.find(r=>r.role==='pivotHierarchy'&&r.index===mapped?.hierarchy&&r.ignore);
      if(!field||!mapped||!hierarchy||!view||!table.dataFields.slice(0,row.index).some(d=>d.field===row.sourceField))
        fail('unlinked dataField sourceField');
      for(const item of [field,mapped,hierarchy,view])consumed.add(item);
      uses.add(row.index);
    }
    if(olap&&table.dataFields.length>1){
      const h=members(read(cache.partPath),'cacheHierarchy'),fields=members(read(cache.partPath),'cacheField');
      const existing=new Set<number>();
      table.dataFields.forEach(({field},i)=>{
        const source=fields[field];
        if(!source||attr(source,'hierarchy')===undefined||uses.has(i))return;
        const id=uint(source,'hierarchy');
        if(h[id]&&flag(h[id],'measure')){
          if(existing.has(id))fail('duplicate OLAP measure without sourceField');
          existing.add(id);
        }
      });
    }
  }
  for(const owner of [...caches,...tables])for(const row of owner.fieldExtensions??[])
    if(row.ignore&&!consumed.has(row))fail(owner.partPath+' orphaned ignored '+row.role);
}
function checkConditional(sheet:Element,rules:readonly {id:string;priority?:number}[]) {
  const formats=new Map<string,{pivot:boolean;priority?:number}>();
  for(const list of nsChildren(sheet,'extLst'))for(const ext of nsChildren(list,'ext')){
    for(const groups of children(ext,x14,'conditionalFormattings'))for(const group of nsChildren(groups,'conditionalFormatting')){
      for(const rule of nsChildren(group,'cfRule')){
        const id=attr(rule,'id');
        if(id)formats.set(id.toUpperCase(),{pivot:flag(group,'pivot'),...optionalField('priority', attr(rule,'priority')===undefined?undefined:uint(rule,'priority'))});
      }
    }
  }
  for(const {id,priority} of rules){
    const rule=formats.get(id);
    if(!rule?.pivot||priority!==undefined&&priority!==rule.priority)fail('conditionalFormat id or priority mismatch');
  }
}

// Keep large tuple arrays and MDX in the AST. The paged selector returns
// bounded names, declared options, resolved owner and list cardinalities.
export function* pivotFieldRows(catalog:{pivotCacheDefinitions?:readonly Owner[];pivotTables?:readonly Owner[]}|undefined) {
  for(const part of [...catalog?.pivotCacheDefinitions??[],...catalog?.pivotTables??[]]){
    for(const r of part.fieldExtensions??[]){
      const properties:Record<string,unknown>={};
      for(const [k,v] of Object.entries(r)){
        if(v===undefined)continue;
        if(isList(v)){properties[k+'Count']=v.length;continue}
        if(k==='tupleSet'&&r.tupleSet){
          const {headers,rows}=r.tupleSet;
          properties.tupleColumns=headers.length;properties.tupleRows=rows.length;continue;
        }
        if(k==='mdxLong'||k==='weightExpression'){properties[k+'Length']=String(v).length;continue}
        if(typeof v==='string'&&v.length>256)properties[k]=v.slice(0,256).replace(/[\uD800-\uDBFF]$/u,'')+'…';
        else properties[k]=v;
      }
      yield {kind:'pivot-field-extension',partPath:part.partPath,cacheId:part.cacheId,readOnly:true,...properties};
      for(const key of ['requiredFeature','lastRefreshFeature','lastUpdateFeature','entities'] as const){
        const list=r[key];
        if(!list)continue;
        for(const [index,item] of list.entries()){
          const name=typeof item==='string'?item:item.name;
          yield {kind:'pivot-version-item',partPath:part.partPath,cacheId:part.cacheId,readOnly:true,role:r.role,key,index,
            name:name.length>256?name.slice(0,256).replace(/[\uD800-\uDBFF]$/u,'')+'…':name,nameLength:name.length,
            ...(typeof item!=='string'&&{type:item.type,...(item.typeDefaulted&&{typeDefaulted:true})})};
        }
      }
    }
  }
}
