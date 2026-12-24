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
import {parseXlsxCellRangeReference} from '../spreadsheet/cellReference.js';
import {xlsxIsoDateSerial,type XlsxDateSystem} from '../spreadsheet/dateSerial.js';
import {conditionalMatches} from './conditionalView.js';
import {orderedVisualValues} from '../spreadsheet/cellPresentation.js';

import type { XlsxFilterCriteria } from '../spreadsheet/spreadsheetTypes.js';
type Criteria = Extract<XlsxFilterCriteria, {kind:'top10'|'dynamic'}>;
type Column = {columnId:number;criteria?:XlsxFilterCriteria};
type Filter = {reference?:string;columns:readonly Column[]};
type Cell = {row:number;column:number;content?:{kind:string;value?:unknown;iso?:string};formula?:unknown};
type Rule = import('../spreadsheet/cellPresentation.js').Rule;
type Sheet = {cells:readonly Cell[];conditionalFormattingRules?:readonly Rule[]};
type Threshold = {columnId:number;kind:'top10'|'dynamic';criteria:Criteria};

function numeric(cell:Cell,system:XlsxDateSystem) {
  const content=cell.content;
  if(content?.kind==='number'&&typeof content.value==='number')return content.value;
  if(content?.kind==='date'&&content.iso)return xlsxIsoDateSerial(content.iso,system);
  return undefined;
}

// A date is supplied by the caller so a saved command and its replay always
// describe the same interval, including at midnight and across time zones.
function interval(type:string,asOf:string,system:XlsxDateSystem) {
  const date=new Date(asOf+'T00:00:00Z');
  if(!/^\d{4}-\d{2}-\d{2}$/u.test(asOf)||!Number.isFinite(date.getTime())||
      date.toISOString().slice(0,10)!==asOf)
    throw new Error('重新应用相对日期筛选需要有效日期（YYYY-MM-DD）。');
  const year=date.getUTCFullYear(),month=date.getUTCMonth(),day=date.getUTCDate();
  const offset=type.startsWith('next')?1:type.startsWith('last')?-1:0;
  const at=(m:number,d:number)=>new Date(Date.UTC(year,m,d)).toISOString().slice(0,10);
  let from:string,to:string;
  if(['tomorrow','today','yesterday'].includes(type)){
    const start=day+(type==='tomorrow'?1:type==='yesterday'?-1:0);
    from=at(month,start);to=at(month,start+1);
  }else if(type.endsWith('Week')){
    const start=day-date.getUTCDay()+offset*7;
    from=at(month,start);to=at(month,start+7);
  }else if(type==='yearToDate'){
    from=at(0,1);to=at(month,day+1);
  }else {
    const span=type.endsWith('Year')?12:type.endsWith('Quarter')?3:1;
    const first=(Math.floor(month/span)+offset)*span;
    from=at(first,1);to=at(first+span,1);
  }
  return {value:xlsxIsoDateSerial(from,system),maximumValue:xlsxIsoDateSerial(to,system),
    valueIso:from+'T00:00:00',maximumValueIso:to+'T00:00:00'};
}

function refresh(criteria:Criteria,values:number[],asOf:string,system:XlsxDateSystem,strict:boolean):Criteria {
  if(criteria.kind==='top10'){
    const requested=criteria.value;
    const size=criteria.percent?Math.max(1,Math.floor(values.length*requested/100)):Math.floor(requested);
    const sorted=orderedVisualValues(values);
    const rank=Math.min(size,sorted.length);
    const {filterValue:prior,...other}=criteria;
    if(!rank)return other;
    return {...other,...optionalField('filterValue', sorted[criteria.top?sorted.length-rank:rank-1])};
  }
  const type=criteria.type;
  if(type==='null'||/^[QM]\d+$/u.test(type))return {kind:criteria.kind,type};
  if(type==='aboveAverage'||type==='belowAverage'){
    const {value,maximumValue,valueIso,maximumValueIso,...other}=criteria;
    if(!values.length)return other;
    // Dividing every addend first puts six identical ones below one. Keep
    // exact ties, and scale the sum only when the raw total overflows.
    if(values.every(n=>n===values[0]))return {...other,...optionalField('value', values[0])};
    const total=values.reduce((a,b)=>a+b,0);
    const scale=Number.isFinite(total)?1:values.reduce((a,b)=>Math.max(a,Math.abs(b)),0);
    const mean=Number.isFinite(total)?total/values.length:values.reduce((a,b)=>a+b/scale,0)/values.length*scale;
    return {...other,value:mean};
  }
  const bounds=interval(type,asOf,system);
  // Strict omits maxVal, including for workbooks using the 1904 calendar.
  const iso=strict||criteria.valueIso!==undefined||criteria.maximumValueIso!==undefined;
  const serial=!strict&&(!iso||criteria.value!==undefined||criteria.maximumValue!==undefined);
  return {kind:criteria.kind,type,...(serial&&{value:bounds.value,maximumValue:bounds.maximumValue}),
    ...(iso&&{valueIso:bounds.valueIso,maximumValueIso:bounds.maximumValueIso})};
}

export function refreshedFilter<F extends Filter>(sheet:Sheet,filter:F,asOf:string|undefined,system:XlsxDateSystem,strict=false) {
  if(!filter.reference)throw new Error('Missing XLSX filter reference');
  const {start,end}=parseXlsxCellRangeReference(filter.reference);
  const changes:Threshold[]=[];
  const columns=filter.columns.map(column=>{
    const rule=column.criteria;
    if(!rule||rule.kind!=='dynamic'&&rule.kind!=='top10')return column;
    const values:number[]=[];
    const needsNumbers=rule.kind==='top10'||rule.type?.endsWith('Average');
    if(needsNumbers)for(const cell of sheet.cells){
      if(cell.column!==start.column+column.columnId||cell.row<=start.row||cell.row>end.row)continue;
      const value=numeric(cell,system);
      if(value!==undefined)values.push(value);
      else if(!cell.content&&cell.formula)throw new Error('筛选列中的公式缺少计算结果，请先重算。');
    }
    const criteria=Object.freeze(refresh(rule,values,asOf??"",system,strict));
    if(rule.kind==='top10' && criteria.kind==='top10' && rule.filterValue===criteria.filterValue ||
       rule.kind==='dynamic' && criteria.kind==='dynamic' && rule.value===criteria.value &&
       rule.maximumValue===criteria.maximumValue && rule.valueIso===criteria.valueIso &&
       rule.maximumValueIso===criteria.maximumValueIso) return column;
    changes.push({columnId:column.columnId,kind:rule.kind,criteria});
    return Object.freeze({...column,criteria});
  });
  return {changes,filter:changes.length?Object.freeze({...filter,columns:Object.freeze(columns)}):filter};
}

// Match the renderer's rule order, stopIfTrue and complete visual range.
// Read-only aggregate callers have no workbook AST. Never start a nested
// formula calculation from that path.
export function filterIconReader(sheet:Sheet,system:XlsxDateSystem,ast?:Parameters<typeof conditionalMatches>[0]) {
  if(!ast&&sheet.conditionalFormattingRules?.some(rule=>rule.stopIfTrue||rule.visual?.thresholds?.some(t=>t.type==='formula')))
    return ()=>undefined;
  const context=ast??{sharedStrings:[]};
  return (cell:Cell)=>{
    const value=numeric(cell,system);
    if(value===undefined)return !cell.content&&cell.formula?undefined:null;
    const rules=conditionalMatches(context,sheet,cell,value);
    for(const {activeVisual:visual} of rules)
      if(visual?.kind==='iconSet')return visual.iconSet+':'+visual.iconIndex;
    return null;
  };
}
