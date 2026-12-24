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
import { attr,children,structure,text,type Element } from './linkedExtension.js';
import { isPivotAggregation,pivot2023Calculation } from './pivotCalculationSettings.js';
import { x14 } from './sourceExtensionHost.js';

type Entry={subtotalType:string;itemLocation?:number;itemKind?:string};
type Setting={
  element:string;host:string;index:number;field?:number;area?:number;axis?:string;
  binding:'reference'|'field'|'unresolved-line'|'unresolved-item';
  subtotals:readonly Entry[];
};
type Source={partPath?:string;cacheId?:number;subtotalExtensions?:readonly Setting[]};
const area='pivotAreaReferenceSubtotals',field='pivotFieldSubtotals',line='pivotFieldSubtotalLineItems';
const isSetting=(node:Element)=>node.name.namespaceUri===pivot2023Calculation&&[area,field,line].includes(node.name.localName);
const recognized=new Set(['default','sum','countA','avg','max','min','product','count','stdDev','stdDevP','var','varP']);
function fail(reason:string):never{throw new Error('XLSX pivot subtotal: '+reason)}
function unsigned(value:string|undefined,name:string) {
  if(!value||!/^[\t\r\n ]*[+-]?\d+[\t\r\n ]*$/u.test(value)||Number(value)<0||Number(value)>0xffffffff)
    fail('invalid '+name);
  return Number(value)||0;
}

function read(node:Element,items:Element[]):readonly Entry[] {
  const name=node.name.localName;
  const key=name===line?'subtotalLineItem':'subtotal';
  structure(node,[],[key],key);
  const list=children(node);
  if(!list.length&&name!==field)fail('empty '+name);
  return Object.freeze(list.map(entry=>{
    structure(entry,name===area?['subtotalType']:['subtotalType','itemLocation'],[]);
    const subtotalType=attr(entry,'subtotalType');
    if(!subtotalType||!isPivotAggregation(subtotalType))fail('invalid subtotalType');
    if(name===area)return Object.freeze({subtotalType});
    const itemLocation=unsigned(attr(entry,'itemLocation'),'itemLocation');
    const member=items[itemLocation];
    const itemKind=member&&attr(member,'t');
    return Object.freeze({subtotalType,itemLocation,...(itemKind&&{itemKind})});
  }));
}

// [MS-XLSX] §§2.6.266, 268–271. CT_PivotAreaReference is also used
// in worksheet selections and cache calculated items. Walk only known
// hosts, never another vendor's sample XML.
export function pivotSubtotalSettings(root:Element) {
  const main=root.name.namespaceUri;
  const local=(node:Element,name:string)=>children(node,main,name);
  const fields=local(root,'pivotFields')[0];
  const ordinals=new Map((fields?local(fields,'pivotField'):[]).map((e,i)=>[e,i]));
  const result:Setting[]=[];
  let areaNo=0;
  type Visit={owner:Element;reference?:{area:number;index:number;axis?:string}};
  const pending:Visit[]=[{owner:root}];
  while(pending.length){
    const nextItem=pending.pop();
    if (!nextItem) break;
    const {owner,reference}=nextItem;
    const host=owner.name.localName;
    const seen=new Set<string>();
    const next:Visit[]=[];
    const index=host==='pivotArea'?areaNo++:undefined;
    for(const node of children(owner)){
      if(isSetting(node))fail('unwrapped declaration');
      const uri=node.name.namespaceUri;
      if(uri!==main&&uri!==x14)continue;
      const name=node.name.localName;
      if(name!=='extLst'){
        if(!node.children.length||['sharedItems','groupItems','cacheFields','sheetData'].includes(name))continue;
        if(index!==undefined&&name==='references'&&uri===main){
          const refs=children(node);
          for(const [i,ref] of refs.entries())if(ref.name.namespaceUri===main&&ref.name.localName==='reference')
            next.push({owner:ref,reference:{area:index,index:i,...optionalField('axis', attr(owner,'axis'))}});
        }else next.push({owner:node});
        continue;
      }
      for(const ext of children(node)){
        if(isSetting(ext))fail('missing ext');
        const payload=children(ext);
        const declaration=payload.find(isSetting);
        if(!declaration){
          if(owner===root&&root.name.localName==='pivotTableDefinition'&&
             attr(ext,'uri')?.toUpperCase()==='{962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2}')
            for(const item of children(ext,x14,'pivotTableDefinition'))next.push({owner:item});
          continue;
        }
        const element=declaration.name.localName;
        if(seen.has(element)||uri!==main||ext.name.namespaceUri!==main||ext.name.localName!=='ext'||
           local(owner,'extLst').length!==1||payload.length!==1||text(ext).trim())fail('invalid host or duplicate '+element);
        seen.add(element);
        const pos=ordinals.get(owner);
        if(element===area){
          if(!reference)fail('expected pivot area reference');
          const member=attr(owner,'field');
          result.push(Object.freeze({element,host,...reference,binding:'reference',
            ...(member!==undefined&&{field:unsigned(member,'reference field')}),subtotals:read(declaration,[])}));
        }else if(element===field){
          if(pos===undefined)fail('expected pivotField');
          const list=local(owner,'items')[0];
          const subtotals=read(declaration,list?local(list,'item'):[]);
          // Rebuilding rows requires a distinct fallback kind for each
          // subtotal. Keep repeated positions or ambiguous kinds intact.
          const resolved=subtotals.every(item=>item.itemKind!==undefined&&recognized.has(item.itemKind))
            &&new Set(subtotals.map(item=>item.itemKind)).size===subtotals.length;
          result.push(Object.freeze({element,host,index:pos,field:pos,...optionalField('axis', attr(owner,'axis')),
            binding:resolved?'field':'unresolved-item',subtotals}));
        }else{
          // CT_I, CT_rowItems and CT_colItems lack an extLst. The published
          // schema supplies neither an axis nor a URI for these line records.
          if(pos===undefined&&!(owner===root&&host==='pivotTableDefinition'))fail('unexpected line host');
          result.push(Object.freeze({element,host,index:pos??0,...(pos!==undefined&&{field:pos,...optionalField('axis', attr(owner,'axis'))}),
            binding:'unresolved-line',subtotals:read(declaration,[])}));
        }
      }
    }
    for(let i=next.length-1;i>=0;i--)pending.push(itemAt(next, i));
  }
  return result.length?{subtotalExtensions:Object.freeze(result)}:{};
}

function *rows(source:Source,location:object={}) {
  for(const entry of source.subtotalExtensions??[]){
    const {subtotals,...setting}=entry;
    const common={kind:'pivot-subtotal',namespaceUri:pivot2023Calculation,...location,...setting,
      count:subtotals.length,readOnly:true};
    if(!subtotals.length)yield common;
    for(const [ordinal,item] of subtotals.entries())yield {...common,ordinal,...item};
  }
}
export function *pivotSubtotalRows(data:{pivotTables?:readonly Source[];pivotCacheDefinitions?:readonly Source[]}|undefined,
  sheets:Iterable<{id:string;views?:readonly Source[]}, void, void>) {

  for(const part of [...data?.pivotCacheDefinitions??[],...data?.pivotTables??[]])
    yield* rows(part,{partPath:part.partPath,cacheId:part.cacheId});
  for(const sheet of sheets)
    for(const [view,entry] of (sheet.views??[]).entries())yield* rows(entry,{sheetId:sheet.id,view});
}
