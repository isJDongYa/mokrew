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
import type { FormulaValue as Value } from './calculationTypes.js';
type Values = {
  number:(n:number)=>Value; error:(code:string)=>Value; text:(text:string)=>Value;
  array:(rows:Value[][])=>Value; numeric:(s:Value)=>number|undefined;
  string:(s:Value)=>string; maximumCells:number;
};
export const localizedText = new Set(['NUMBERVALUE','UNICHAR','UNICODE','TEXTBEFORE','TEXTAFTER','TEXTSPLIT']);
const quote = (s:string)=>s.replace(/[.*+?^${}()|[\]\\]/gu,'\\$&');

function numericText(source:string, decimal:string, group:string):number|undefined {
  if (!decimal || decimal===group) return;
  let raw=source.replace(/\s/gu,'');
  if (!raw) return 0;
  const suffix=raw.match(/%+$/u)?.[0].length??0;
  if (suffix) raw=raw.slice(0,-suffix);
  // Only the requested decimal separator is legal. A period left in
  // the input must never become an implicit JavaScript decimal point.
  if (raw.includes('.') && decimal!=='.' && group!=='.') return;
  const parts=raw.split(decimal);
  if (parts.length>2 || group && parts[1]?.includes(group)) return;
  if (group) parts[0]=itemAt(parts, 0).split(group).join('');
  const literal=parts.join('.');
  if (!/^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/u.test(literal)) return;
  const value=Number(literal)*Math.pow(.01,suffix);
  return Number.isFinite(value) ? value : undefined;
}

export function evaluateLocalizedText(name:string,args:Value[],api:Values,locale?:string):Value {
  const invalid=()=>api.error('#VALUE!');
  const first=(index:number):Value=>{
    const item=args[index];
    return (item?.kind==='array' ? item.rows[0]?.[0] : item) ?? {kind:'blank'};
  };
  const arg=(i:number,fallback:number)=>first(i).kind==='blank' ? fallback : api.numeric(first(i));
  const fault=args.slice(0,5).map((_,i)=>first(i)).find(v=>v.kind==='error');
  if (fault) return fault;
  const input=api.string(first(0));
  if (name==='NUMBERVALUE') {
    if (!args.length || args.length>3) return invalid();
    let decimal='.', group=',';
    if (locale) {
      try {
        const parts=new Intl.NumberFormat(locale).formatToParts(12345.6);
        decimal=parts.find(item=>item.type==='decimal')?.value ?? decimal;
        group=parts.find(item=>item.type==='group')?.value ?? group;
      } catch { return invalid(); }
    }
    const separator=(i:number,fallback:string)=>first(i).kind==='blank' ? fallback : Array.from(api.string(first(i)))[0] ?? '';
    const value=numericText(input,separator(1,decimal),separator(2,group));
    return value===undefined ? invalid() : api.number(value);
  }
  if (name==='UNICODE' || name==='UNICHAR') {
    if (args.length!==1) return invalid();
    const point=name==='UNICODE' ? input.codePointAt(0) : Math.trunc(api.numeric(first(0)) ?? NaN);
    if (!point || point<0 || point>0x10ffff) return invalid();
    if (point>=0xd800 && point<=0xdfff) return name==='UNICODE' ? invalid() : api.error('#N/A');
    return name==='UNICODE' ? api.number(point) : api.text(String.fromCodePoint(point));
  }
  if (args.length<2 || args.length>6) return invalid();
  if (name==='TEXTSPLIT') {
    for(const item of args.slice(1,3)) if(item.kind==='array') {
      const issue=item.rows.flat().find(v=>v.kind==='error');
      if(issue)return issue;
    }
    const delimiters=(i:number)=>{
      const raw=args[i];
      return (raw?.kind==='array' ? raw.rows.flat() : raw ? [raw] : []).map(api.string).filter(Boolean);
    };
    const cols=delimiters(1),rows=delimiters(2);
    const ignore=arg(3,0), insensitive=arg(4,0);
    if ((!cols.length&&!rows.length) || ignore===undefined || insensitive===undefined ||
        ![0,1].includes(insensitive) || cols.length+rows.length>256) return invalid();
    const split=(values:string[])=>{
      const regex=values.length ? new RegExp(values.map(quote).join('|'),insensitive ? 'iu':'u') : undefined;
      return (value:string)=>{
        const items=regex ? value.split(regex) : [value];
        return ignore ? items.filter(Boolean) : items;
      };
    };
    const columns=split(cols);
    const result=split(rows)(input).map(row=>columns(row).map(api.text));
    const width=result.reduce((maximum,row)=>Math.max(maximum,row.length),0);
    if (!width || result.length*width>api.maximumCells) return api.error('#CALC!');
    const pad=args.length>5 ? first(5) : api.error('#N/A');
    for(const row of result) while(row.length<width) row.push(pad);
    return api.array(result);
  }
  const delimiters=args[1]?.kind==='array' ? args[1].rows.flat() : [first(1)];
  const issue=delimiters.find(s=>s.kind==='error');
  if(issue)return issue;
  const delimiter=delimiters.map(s=>quote(api.string(s))).join('|');
  const instance=Math.trunc(arg(2,1)??NaN), mode=arg(3,0), end=arg(4,0);
  if (!instance || mode===undefined || end===undefined || ![0,1].includes(mode) || ![0,1].includes(end)) return invalid();
  const before=name==='TEXTBEFORE';
  if (before && !input) return api.text('');
  if (!delimiter) return api.text(before===(instance>0) ? '' : input);
  if (Math.abs(instance)>Array.from(input).length && input) return invalid();
  const matches=[...input.matchAll(new RegExp(delimiter,mode?'igu':'gu'))];
  const match=matches.at(instance>0 ? instance-1 : instance);
  if (match) return api.text(before ? input.slice(0,match.index) : input.slice(match.index+match[0].length));
  if (end && Math.abs(instance)===matches.length+1) return api.text(before===(instance>0) ? input : '');
  return args.length===6 ? first(5) : api.error('#N/A');
}
