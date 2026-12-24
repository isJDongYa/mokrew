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
import {attr,children,flag,guid,structure,text,type Element} from './linkedExtension.js';
import {child,string,uint,x14} from './sourceExtensionHost.js';
import {decodeSpreadsheetText} from './spreadsheetText.js';
import {parseXlsxFormula} from './formulaLanguage.js';
import {OOXML_NAMESPACE as ns} from '@mokrew/document/opc/ooxml/namespaces';

// [MS-XLSX] §2.6.32, §§2.6.37–43, 49–50. What-if metadata is inert.
// Parsing it never submits MDX, refreshes external data or applies edits.
function fail(why:string):never{throw new Error('Invalid PivotTable view '+why)}
const xm='http://schemas.microsoft.com/office/excel/2006/main';
const allocations=['equalAllocation','equalIncrement','weightedAllocation','weightedIncrement'];
function allocation(e:Element,change=false){
  const allocationMethod=attr(e,'allocationMethod')??'equalAllocation';
  if(!allocations.includes(allocationMethod))fail('allocationMethod');
  const weightExpression=attr(e,'weightExpression')===undefined?undefined:string(e,'weightExpression',65535);
  if(change&&weightExpression!==undefined&&!allocationMethod.startsWith('weighted'))fail('weightExpression on equal allocation');
  return {allocationMethod,weightExpression};
}
function scalar(e:Element,max:number,allowType=false) {
  if(children(e).length||e.attributes.some(({name:n})=>n.namespaceUri!==ns.xmlns&&
    (!allowType||n.namespaceUri||n.localName!=='valueType')))fail('invalid '+e.name.localName);
  const value=decodeSpreadsheetText(text(e));
  if(!value||value.length>max&&Array.from(value).length>max)fail(e.name.localName+' length');
  return value;
}
function editValue(e:Element|undefined) {
  if(!e)fail('missing editValue');
  const valueType=attr(e,'valueType');
  if(!valueType||!['number','dateTime','string','boolean','error'].includes(valueType))fail('valueType');
  return {valueType,value:scalar(e,32767,true)};
}
// pivotArea and pivotAreas can have an x14 tag but their declared types
// are SML, so their direct children must be SML elements.
function areaContent(node:Element,attrs:string[],keys:string[],repeat?:string) {
  const uri=children(node)[0]?.name.namespaceUri??ns.spreadsheetml;
  if(uri!==ns.spreadsheetml&&uri!==ns.strictSpreadsheetml)fail('pivotArea namespace');
  structure({...node,name:{...node.name,namespaceUri:uri}},attrs,keys,repeat);
}
function area(node:Element|undefined){
  if(!node)fail('missing pivotArea');
  const flags=['dataOnly','labelOnly','grandRow','grandCol','cacheIndex','outline','collapsedLevelsAreSubtotals'];
  areaContent(node,['field','type','axis','offset','fieldPosition',...flags],['references','extLst']);
  if(attr(node,'fieldPosition')!==undefined)uint(node,'fieldPosition');
  for(const key of flags)flag(node,key);
  const kind=attr(node,'type')??'normal',axis=attr(node,'axis');
  if(!['none','normal','data','all','origin','button','topEnd','topRight'].includes(kind)||
    axis!==undefined&&!['axisRow','axisCol','axisPage','axisValues'].includes(axis))fail('pivotArea type or axis');
  const field=attr(node,'field');
  if(field!==undefined&&(!/^[+-]?\d+$/u.test(field.trim())||Number(field)<-2147483648||Number(field)>2147483647))fail('pivotArea field');
  const attributes=Object.fromEntries(node.attributes.filter(a=>!a.name.namespaceUri).map(a=>[a.name.localName,a.value]));
  const refs=children(node).find(e=>e.name.localName==='references');
  if(refs){
    structure(refs,['count'],['reference'],'reference');
    if(!children(refs).length)fail('empty references');
  }
  const options=['selected','byPosition','relative','defaultSubtotal','sumSubtotal','countASubtotal','avgSubtotal',
    'maxSubtotal','minSubtotal','productSubtotal','countSubtotal','stdDevSubtotal','stdDevPSubtotal','varSubtotal','varPSubtotal'];
  const references=refs?children(refs,refs.name.namespaceUri,'reference').map(item=>{
    structure(item,['field','count',...options],['x','extLst'],'x');
    for(const key of options)flag(item,key);
    const indexes=children(item,item.name.namespaceUri,'x').map(x=>{structure(x,['v'],[]);return uint(x,'v')});
    if(uint(item,'count','',indexes.length)!==indexes.length)fail('reference count');
    return {field:attr(item,'field')===undefined?undefined:uint(item,'field'),indexes};
  }):[];
  if(refs&&uint(refs,'count','',references.length)!==references.length)fail('references count');
  return {kind,attributes,references};
}
function list<T>(node:Element,group:string,tag:string,parse:(e:Element)=>T) {
  const parent=child(node,group);
  if(!parent)return;
  structure(parent,group==='conditionalFormats'?['count']:[],[tag],tag);
  const items=children(parent);
  if(!items.length||uint(parent,'count','',items.length)!==items.length)fail(group+' count');
  return items.map(parse);
}
function tuple(e:Element) {
  const tupleItems=list(e,'tupleItems','tupleItem',entry=>scalar(entry,65535));
  if(!tupleItems||tupleItems.length>=2**31)fail('missing or oversized tupleItems');
  return tupleItems;
}
function userInput(e:Element) {
  const input=child(e,'userEdit');
  if(!input||text(input).trim()||children(input).length!==1||
      input.attributes.some(a=>a.name.namespaceUri!==ns.xmlns))fail('userEdit choice');
  const formula=child(input,'f',xm);
  if(!formula)return editValue(child(input,'editValue',x14));
  const value=scalar(formula,8192);
  parseXlsxFormula(value);
  return {valueType:'formula',value};
}
function conditional(e:Element){
  structure(e,['type','scope','id','priority'],['pivotAreas','extLst']);
  const scope=attr(e,'scope')??'selection',priority=attr(e,'priority')===undefined?undefined:uint(e,'priority');
  if((attr(e,'type')??'none')!=='none'||!['selection','field','data'].includes(scope)||priority===0)fail('conditionalFormat scope, type or priority');
  const container=child(e,'pivotAreas');
  if(container)areaContent(container,['count'],['pivotArea'],'pivotArea');
  const areas=container?children(container).map(area):[];
  if(container&&uint(container,'count','',areas.length)!==areas.length)fail('pivotAreas count');
  return {scope,priority,id:guid(e,'id'),areas};
}
export function parsePivotView(e:Element) {
  const flags=['fillDownLabelsDefault','visualTotalsForSets','calculatedMembersInFilters','enableEdit','autoApply','hideValuesRow'];
  structure(e,[...flags,'altText','altTextSummary','allocationMethod','weightExpression'],['pivotEdits','pivotChanges','conditionalFormats']);
  const edits=list(e,'pivotEdits','pivotEdit',node=>{
    structure(node,[],['userEdit','tupleItems','pivotArea','extLst']);
    return {input:userInput(node),tupleItems:tuple(node),area:area(child(node,'pivotArea'))};
  });
  const changes=list(e,'pivotChanges','pivotChange',node=>{
    structure(node,['allocationMethod','weightExpression'],['editValue','tupleItems','extLst']);
    return {input:editValue(child(node,'editValue')),tupleItems:tuple(node),...allocation(node,true)};
  });
  const formats=list(e,'conditionalFormats','conditionalFormat',conditional);
  const option=(key:string)=>attr(e,key)===undefined?undefined:string(e,key,2000);
  return {...Object.fromEntries(flags.map(k=>[k,flag(e,k)])),...allocation(e),altText:option('altText'),
    altTextSummary:option('altTextSummary'),edits,changes,formats};
}
