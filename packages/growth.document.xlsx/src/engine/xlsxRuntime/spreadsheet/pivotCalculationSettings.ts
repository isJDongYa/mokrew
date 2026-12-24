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
import { attr, children, structure, text, type Element } from './linkedExtension.js';
import { child } from './sourceExtensionHost.js';

export const pivot2023Calculation = 'http://schemas.microsoft.com/office/spreadsheetml/2023/pivot2023Calculation';
const names = ['distinctCount','median','distinctDuplicates','countValuesDuplicated','countRepeatValues'] as const;
type Aggregation = typeof names[number];
export function isPivotAggregation(name: string): name is Aggregation {
  return names.some(value=>value===name);
}
// §2.7.39. Values are already grouped and typed by the caller.
export function pivotDuplicateCount(operation:string,keys:Iterable<string, void, void>){
  const counts=new Map<string,number>();
  for(const id of keys)counts.set(id,(counts.get(id)??0)+1);
  if(operation==='distinctCount')return counts.size;
  let value=0;
  for(const n of counts.values())if(n>1)
    value+=operation==='distinctDuplicates'?1:operation==='countValuesDuplicated'?n-1:n;
  return value;
}

type Setting = {role:'dataField';index:number;aggregationType:Aggregation;sourceField:number}
  | {role:'pivotField';index:number;featureName:string;ignored:true};
const keys = new Set(['aggregationInfo','featureSupportInfo']);
const match = (e:Element)=>e.name.namespaceUri===pivot2023Calculation&&keys.has(e.name.localName);
function fail(why:string):never {throw new Error('XLSX pivot calculation: '+why)}

// [MS-XLSX] §§2.4.104–105, 2.6.256–257. The older ext identifiers
// in §2.2.4.5 belong to the x14/x15 field declarations, not these.
export function pivotCalculationSettings(root:Element) {
  const sml=root.name.namespaceUri;
  const fields=child(root,'pivotFields'),measures=child(root,'dataFields');
  const owners=new Map<Element,{role:'pivotField'|'dataField';index:number}>();
  const sourceFields=fields?children(fields,sml,'pivotField'):[];
  sourceFields.forEach((value,index)=>owners.set(value,{role:'pivotField',index}));
  if(measures)children(measures,sml,'dataField').forEach((value,index)=>owners.set(value,{role:'dataField',index}));
  const settings:Setting[]=[];
  const ignored=new Set<number>();
  const aggregates=new Map<number,{aggregationType:Aggregation;sourceField:number}>();
  const pending=[root];
  while(pending.length){
    const parent=pending.pop();
    if (!parent) break;
    for(const node of children(parent)){
      if(match(node))fail('unwrapped '+node.name.localName);
      if(node.name.namespaceUri!==sml)continue;
      if(node.name.localName!=='extLst'){
        if(node.children.length&&!['items','rowItems','colItems'].includes(node.name.localName))pending.push(node);
        continue;
      }
      for(const ext of children(node)){
        if(match(ext))fail('missing ext');
        const payload=children(ext);
        const found=payload.find(match);
        if(!found)continue;
        const owner=owners.get(parent);
        if(!owner||ext.name.namespaceUri!==sml||ext.name.localName!=='ext'||payload.length!==1||text(ext).trim()||
            children(parent,sml,'extLst').length!==1)fail('invalid '+found.name.localName+' host');
        const {index,role}=owner;
        if(found.name.localName==='aggregationInfo'){
          if(role!=='dataField'||aggregates.has(index))fail('aggregationInfo host or duplicate');
          structure(found,['aggregationType','sourceField'],[]);
          const aggregationType=attr(found,'aggregationType');
          if(!aggregationType||!isPivotAggregation(aggregationType))fail('invalid aggregationType');
          const raw=attr(found,'sourceField'),sourceField=Number(raw)||0;
          if(!raw||!/^[\t\r\n ]*[+-]?\d+[\t\r\n ]*$/u.test(raw)||sourceField<0||sourceField>=sourceFields.length)
            fail('invalid sourceField');
          aggregates.set(index,{aggregationType,sourceField});
          settings.push(Object.freeze({role,index,aggregationType,sourceField}));
        }else{
          if(role!=='pivotField'||ignored.has(index))fail('featureSupportInfo host or duplicate');
          structure(found,['featureName'],[]);
          const featureName=attr(found,'featureName');
          if(featureName===undefined)fail('missing featureName');
          ignored.add(index);
          settings.push(Object.freeze({role,index,featureName,ignored:true}));
        }
      }
    }
  }
  return {ignored,aggregates,settings:Object.freeze(settings.reverse())};
}

type Table = {partPath?:string;cacheId:number;calculationExtensions?:readonly Setting[]};
export function *pivotCalculationRows(data:{pivotTables?:readonly Table[]}|undefined) {
  for(const table of data?.pivotTables??[])for(const entry of table.calculationExtensions??[]){
    const feature=entry.role==='dataField'?entry:{...entry,featureName:entry.featureName.length>256?
      entry.featureName.slice(0,256).replace(/[\uD800-\uDBFF]$/u,'')+'…':entry.featureName,featureNameLength:entry.featureName.length};
    yield {kind:'pivot-calculation',partPath:table.partPath,cacheId:table.cacheId,namespaceUri:pivot2023Calculation,
      ...feature,readOnly:true};
  }
}
