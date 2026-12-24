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
import { Script } from 'node:vm';
import { valueRows } from './formulaDynamicArrays.js';
import type { FormulaValue as Value } from './calculationTypes.js';
import { sumNumbers } from '../ast/accumulator.js';

type Matrix=Value[][];
type Runtime={
  scalar:(v:Value)=>Value;
  toNumber:(v:Value)=>number|undefined;
  toText:(v:Value)=>string;
  toBoolean:(v:Value)=>boolean;
  compare:(a:Value,b:Value)=>number;
  number:(n:number)=>Value;
  boolean:(v:boolean)=>Value;
  text:(s:string)=>Value;
  error:(s:string)=>Value;
  array:(v:Matrix)=>Value;
  maximumCells:number;
  aggregate?:(rows:Matrix,total?:Matrix)=>Value;
  relativeAggregate?:boolean;
  sheetNames?:string[];
  documentPath?:string;
};
const bounds:Record<string,[number,number]>={
  REGEXTEST:[2,3],REGEXEXTRACT:[2,4],REGEXREPLACE:[3,5],
  NUMBERSTRING:[2,2],ROUNDBANK:[2,2],REGEXP:[2,4],SUBSTITUTES:[3,4],
  ARRAYTOTEXT:[1,2],VALUETOTEXT:[1,2],PERCENTOF:[2,2],REPTARRAY:[2,3],TRIMRANGE:[1,3],
  GROUPBY:[3,8],PIVOTBY:[4,11],BOOKNAME:[0,0],SHEETSNAME:[0,3],ENCODEURL:[1,1],
};
export const localFunctions=new Set(Object.keys(bounds));

function digits(amount:number,mode:number) {
  const chars=mode===2?'零壹贰叁肆伍陆柒捌玖':'○一二三四五六七八九';
  const units=mode===2?'拾佰仟':'十百千';
  const source=String(Math.round(amount));
  if (mode===3 || !Math.round(amount)) return Array.from(source,s=>chars[+s]).join('');
  let out='',pending=false;
  for(let start=0;start<source.length;) {
    const length=(source.length-start-1)%4+1;
    const part=source.slice(start,start+length);
    start+=length;
    for(let i=0;i<part.length;i++) {
      const d=Number(part[i]);
      if (!d) { pending=true; continue }
      if (pending) out+=chars[0];
      pending=false;
      out+=itemAt(chars, d)+(units[part.length-i-2]??'');
    }
    if (+part) {
      out+='万亿兆京'[(source.length-start)/4-1]??'';
      pending=false;
    }
  }
  return out;
}

// Shift decimal digits in base ten. Multiplication by 100 can turn a midpoint into 122.50000000000001.
function halfEven(n:number,places:number) {
  if (!n || places>324) return n;
  if (places < -308) return 0;
  const [mantissa,exponent]=Math.abs(n).toExponential().split('e');
  const shift=Number(exponent)+places;
  if (shift>=16) return n;
  const shifted=Number(mantissa+'e'+shift);
  const lower=Math.floor(shifted);
  const rounded=shifted-lower===.5 ? lower+lower%2 : Math.round(shifted);
  return Math.sign(n)*Number(rounded+'e'+(-places));
}

// Only the constant call below is compiled as JavaScript. Worksheet values and
// patterns are data. A watchdog bounds backtracking even for short patterns.
const boundedMatch = new Script('scan()');
function regexFunction(name:string, input:string, pattern:string, replacement:string, option:number,
  sensitivity:number, api:Runtime):Value {
  const {error,text,boolean,array}=api;
  const invalid=()=>error('#VALUE!');
  if (pattern.length>512 || input.length>32767 || replacement.length>32767 ||
      ![0,1].includes(sensitivity) || !Number.isSafeInteger(option) ||
      name==='REGEXEXTRACT' && ![0,1,2].includes(option)) return invalid();
  // The local engine implements Unicode RegExp syntax and leading PCRE mode
  // switches. Unsupported constructs fail without changing the stored formula.
  const modifier=/^\(\?([ims]+)\)/u.exec(pattern);
  const flags=new Set('gu'+(sensitivity?'i':'')+(modifier?.[1]??''));
  function scan():Value {
    const re=new RegExp(pattern.slice(modifier?.[0].length??0),[...flags].join(''));
    if (name==='REGEXTEST') return boolean(re.test(input));
    if (name==='REGEXEXTRACT') {
      if (option===1) {
        const hits:Value[]=[];
        for (const match of input.matchAll(re)) {
          if (hits.length>=16384) return error('#NUM!');
          hits.push(text(match[0]));
        }
        return hits.length ? array([hits]) : error('#N/A');
      }
      const match=re.exec(input);
      if (!match) return error('#N/A');
      if (option===0) return text(match[0]);
      return match.length>1 ? array([match.slice(1).map(value=>text(value??''))]) : error('#N/A');
    }
    let target=option;
    if (target<0) {
      for (const _ of input.matchAll(re)) target++;
      if (++target<=0) return text(input);
    }
    let result='',count=0,start=0;
    for (const match of input.matchAll(re)) {
      if (target && ++count!==target) continue;
      result+=input.slice(start,match.index);
      // Expand capture references incrementally to cap intermediate strings.
      let offset=0;
      for (const ref of replacement.matchAll(/\$(\d+|\$)/gu)) {
        result+=replacement.slice(offset,ref.index)+(ref[1]==='$'?'$':match[Number(ref[1])]??'');
        if (result.length>32767) return invalid();
        offset=ref.index+ref[0].length;
      }
      result+=replacement.slice(offset);
      if (result.length>32767) return invalid();
      start=match.index+match[0].length;
      if (target) break;
    }
    result+=input.slice(start);
    return result.length<=32767 ? text(result) : invalid();
  }
  try {
    let result:Value|undefined;
    // The VM is an untyped boundary. Accept only the object returned by this scan.
    const returned:unknown=boundedMatch.runInNewContext({scan:()=>result=scan()},
      {timeout:100,contextCodeGeneration:{strings:false,wasm:false}});
    return result && returned===result ? result : invalid();
  } catch {
    return invalid();
  }
}

function regexp(value:string,pattern:string,mode:number,replacement:string|undefined,api:Runtime):Value {
  const {error,text,boolean,array}=api;
  if (![0,1,2,3].includes(mode) || replacement!==undefined && mode!==2) return error('#VALUE!');
  // Bound patterns and reject recursive backtracking, quantified groups and backreferences.
  const syntax=pattern.replace(/\\[^1-9]|\[[^\]]*\]/gu,'x');
  if (pattern.length>512 || value.length>32767 || /\\[1-9]|\)[*+?{]|\(\?[<=!]/u.test(syntax) ||
      (syntax.match(/[*+{]/gu)?.length??0)>8 || /\{\d{5,}/u.test(syntax)) return error('#VALUE!');
  try {
    const re=new RegExp(pattern,'gu');
    if (mode===1) return boolean(re.test(value));
    if (mode===2) {
      const subst=replacement??'';
      if (subst.length * (value.length+1)>2_000_000 || /\$[\x60']/u.test(subst)) return error('#VALUE!');
      const result=value.replace(re,subst);
      return result.length<=32767 ? text(result) : error('#VALUE!');
    }
    if (!mode) {
      const match=re.exec(value);
      return match ? text(match[0]) : error('#N/A');
    }
    const matches=Array.from(value.matchAll(re),m=>text(m[0]));
    if (matches.length>16384) return error('#NUM!');
    if (matches.length) return array([matches]);
  } catch { if (mode===1) return boolean(false) }
  return error('#N/A');
}

function substitute(source:string,from:string[],to:string[],instance:number|undefined,api:Runtime) {
  if (instance!==undefined && (!Number.isInteger(instance)||instance<1) ||
      to.length!==1 && to.length!==from.length || from.length>8192) return api.error('#VALUE!');
  for (const [i,needle] of from.entries()) {
    if (!needle) continue;
    const extra=to[i]??itemAt(to, 0);
    const parts=source.split(needle);
    const count=instance===undefined?parts.length-1:Number(parts.length>instance);
    if (source.length+count*(extra.length-needle.length)>32767) return api.error('#VALUE!');
    if (instance===undefined) source=parts.join(extra);
    else if (count) source=parts.slice(0,instance).join(needle)+extra+parts.slice(instance).join(needle);
  }
  return api.text(source);
}

export function localCall(name:string,args:(Value|undefined)[],api:Runtime):Value {
  const {scalar,toText,toNumber,error,number,text,array}=api;
  const limits=bounds[name];
  const invalid=()=>error('#VALUE!');
  if (!limits) return invalid();
  const [min,max]=limits;
  if (args.length<min||args.length>max) return invalid();
  const arg=(i:number)=>args[i] ? scalar(args[i]) : undefined;
  const num=(i:number,fallback=NaN)=>{const value=arg(i);return value ? toNumber(value)??NaN : fallback};
  const str=(i:number)=>{const value=arg(i);return value ? toText(value) : ''};
  const grid=(i:number)=>args[i]?valueRows(args[i]):[];
  const rows=grid(0);
  const width=rows[0]?.length??0;
  if (name==='BOOKNAME') return api.documentPath ? text(api.documentPath.split(/[\\/]/u).at(-1)??'') : error('#N/A');
  if (name==='SHEETSNAME') {
    if (!api.sheetNames?.length) return invalid();
    if (args[2]) return error('#N/A');
    const names=api.sheetNames.map(text);
    return array(num(1,0) ? names.map(n=>[n]) : [names]);
  }
  if (name==='GROUPBY'||name==='PIVOTBY') return groupTable(name==='PIVOTBY',args,api);
  if (name==='ARRAYTOTEXT'||name==='VALUETOTEXT') {
    const issue=arg(1);
    if (issue?.kind==='error') return issue;
    const mode=num(1,0);
    if (!rows.length || ![0,1].includes(mode)) return invalid();
    const stringify=(v:Value)=>mode && v.kind==='text' ? '"'+v.value.replaceAll('"','""')+'"' : toText(v);
    if (name==='VALUETOTEXT') {
      const convert=(v:Value)=>{
        const output=stringify(v);
        return output.length>32767 ? invalid() : text(output);
      };
      const first=arg(0);
      return args[0]?.kind==='array' ? array(rows.map(row=>row.map(convert))) : first ? convert(first) : invalid();
    }
    let output=mode?'{':'';
    for (const [i,row] of rows.entries()) {
      if (i) output+=mode?';':', ';
      for (const [j,cell] of row.entries()) {
        if (j) output+=mode?',':', ';
        output+=stringify(cell);
        if (output.length+mode>32767) return invalid();
      }
    }
    return text(output+(mode?'}':''));
  }
  if (name==='REPTARRAY') {
    const down=num(1),across=num(2,1);
    if (![down,across].every(n=>Number.isSafeInteger(n)&&n>0)||!width) return invalid();
    if (rows.length*width*down*across>api.maximumCells) return error('#NUM!');
    return array(Array.from({length:rows.length*down},(_,i)=>Array.from({length:width*across},(_,j)=>itemAt(itemAt(rows, i%rows.length), j%width))));
  }
  if (name==='TRIMRANGE') {
    const r=num(1,3),c=num(2,3);
    if (![r,c].every(n=>Number.isInteger(n)&&n>=0&&n<=3)) return invalid();
    let top=rows.length,bottom=-1,left=width,right=-1;
    rows.forEach((row,i)=>row.forEach((v,j)=>{
      if (v.kind==='blank') return;
      top=Math.min(i,top);bottom=Math.max(i,bottom);
      left=Math.min(j,left);right=Math.max(j,right);
    }));
    if (right<0 && (r||c)) return error('#REF!');
    return array(rows.slice(r&1?top:0,r&2?bottom+1:rows.length).map(row=>row.slice(c&1?left:0,c&2?right+1:width)));
  }
  for (const a of args) if (a) {
    for(const row of valueRows(a)) for(const v of row) if(v.kind==='error') return v;
  }
  if (name==='PERCENTOF') {
    const sum=(i:number)=>sumNumbers(grid(i).flatMap(row=>row.flatMap(v=>v.kind==='number'?[v.value]:[])));
    const denominator=sum(1);
    if(denominator===0)return error('#DIV/0!');
    const result=sum(0)/denominator;
    return Number.isFinite(denominator)&&Number.isFinite(result)?number(result):error('#NUM!');
  }
  if (name==='REGEXTEST' || name==='REGEXEXTRACT' || name==='REGEXREPLACE') {
    if (!args[0] || !args[1] || name==='REGEXREPLACE' && !args[2]) return invalid();
    const option=name==='REGEXTEST' ? 0 : num(max-2,0);
    return regexFunction(name,str(0),str(1),name==='REGEXREPLACE'?str(2):'',option,num(max-1,0),api);
  }
  if (name==='REGEXP') return regexp(str(0),str(1),num(2,0),args[3]?str(3):undefined,api);
  if (name==='SUBSTITUTES') return substitute(str(0),grid(1).flat().map(toText),grid(2).flat().map(toText),args[3]?num(3):undefined,api);
  if (name==='ENCODEURL') {
    try {
      const escaped=encodeURIComponent(str(0)).replace(/[!'()*]/gu,c=>'%'+c.charCodeAt(0).toString(16).toUpperCase());
      return escaped.length>32767 ? invalid() : text(escaped);
    }
    catch { return invalid() }
  }
  const n=num(0),mode=Math.trunc(num(1));
  if (!Number.isFinite(n)||!Number.isFinite(mode)) return invalid();
  if (name==='ROUNDBANK') {
    const result=halfEven(n,mode);
    return Number.isFinite(result)?number(result):error('#NUM!');
  }
  if (name==='NUMBERSTRING') return n<0 || n>=1e16 || mode<1 || mode>3 ? error('#NUM!') : text(digits(n,mode));
  return invalid();
}

// Materialize each bucket once. Totals aggregate the source records, so a mean remains weighted.
function groupTable(pivot:boolean,args:(Value|undefined)[],api:Runtime):Value {
  const {array,text,scalar,toNumber,error,compare,aggregate}=api;
  const invalid=()=>error('#VALUE!');
  const at=(i:number)=>args[i] ? valueRows(args[i]) : [];
  const option=(i:number,def:number)=>args[i]?toNumber(scalar(args[i]))??NaN:def;
  const rows=at(0),columns=pivot?at(1):[],values=at(pivot?2:1);
  const filters=at(pivot?9:6);
  const rw=rows[0]?.length??0,cw=columns[0]?.length??0,vw=values[0]?.length??0;
  if (!aggregate || !rw || !vw || pivot && (!cw || columns.length!==rows.length) ||
      values.length!==rows.length || filters.length && (filters.length!==rows.length || filters[0]?.length!==1)) return invalid();
  const headers=option(pivot?4:3,values.length>1 && itemAt(itemAt(values, 0), 0).kind==='text' && itemAt(itemAt(values, 1), 0).kind==='number' ? 1 : 0);
  const relation=pivot?0:option(7,0), relative=pivot?option(10,0):2;
  const rTotal=option(pivot?5:4,relation?1:rw), cTotal=pivot?option(7,cw):0;
  const order=(index:number,width:number)=>{
    const orders=at(index).flat().map(v=>toNumber(v)??NaN);
    if (!orders.length) return [1];
    if (orders.some(v=>!Number.isInteger(v)||!v||Math.abs(v)>(orders.length>1?width:width+vw))) return;
    return orders;
  };
  const rOrder=order(pivot?6:5,rw),cOrder=pivot?order(8,cw):[1];
  if (![0,1,2,3].includes(headers) || ![0,1].includes(relation) || ![0,1,2,3,4].includes(relative)
      || !Number.isInteger(rTotal) || Math.abs(rTotal)>(relation?1:rw)
      || !Number.isInteger(cTotal) || Math.abs(cTotal)>cw || !rOrder || !cOrder) return invalid();

  // Keep the source row numbers. Recomputing a subtotal from the underlying
  // records (not a sum of displayed children) matters for AVERAGE and lambdas.
  type Group={label:readonly Value[];members:number[];parent?:Group;index?:Set<number>};
  const active:number[]=[];
  for (let i=headers%2;i<rows.length;i++) {
    const flag=filters[i]?.[0];
    if (flag?.kind==='error') return flag;
    if (flag && !api.toBoolean(flag)) continue;
    active.push(i);
  }
  if (!active.length) return error('#CALC!');
  const pick=(members:number[],column:number)=>members.map(i=>[itemAt(itemAt(values, i), column)]);
  const totals=new WeakMap<number[],Map<number,Matrix>>();
  const base=(members:number[],column:number)=>{
    let columns=totals.get(members);
    if (!columns) totals.set(members,columns=new Map<number, Matrix>());
    let result=columns.get(column);
    if (!result) columns.set(column,result=pick(members,column));
    return result;
  };
  const axis=(data:readonly (readonly Value[])[],width:number,depth:number,orders:number[])=>{
    const root:Group={label:Array.from({length:width},(_,i)=>text(i?'':'总计')),members:active};
    if (!width) return [root];
    const flat:Group[]=[];
    const requested=orders.map(v=>Math.abs(v)-1);
    const overall=orders.length===1 && itemAt(requested, 0)>=width;
    const descend=(parent:Group,level:number)=>{
      const groups=new Map<string,Group>();
      for (const i of parent.members) {
        const fields=itemAt(data, i);
        const key=JSON.stringify((relation?fields:[itemAt(fields, level)]).map(item=>
          item.kind==='text' ? [item.kind,item.value.toLowerCase()] : item));
        let group=groups.get(key);
        if (!group) {
          const label=relation||level+1===width?fields:fields.map((v,j)=>j<=level?v:text(j===level+1?'小计':''));
          groups.set(key,group={label,members:[],parent});
        }
        group.members.push(i);
      }
      const sorted=[...groups.values()].map(group=>{
        const summary=overall?aggregate(pick(group.members,itemAt(requested, 0)-width),api.relativeAggregate?base(parent.members,itemAt(requested, 0)-width):undefined):undefined;
        return {group,summary};
      });
      sorted.sort((a,b)=>{
        if (a.summary && b.summary) return Math.sign(itemAt(orders, 0))*compare(a.summary,b.summary);
        if (!relation) {
          const direction=orders.find(v=>Math.abs(v)===level+1)??1;
          return Math.sign(direction)*compare(itemAt(a.group.label, level),itemAt(b.group.label, level));
        }
        for (const v of orders) {
          const i=Math.abs(v)-1;
          const result=Math.sign(v)*compare(itemAt(a.group.label, i),itemAt(b.group.label, i));
          if (result) return result;
        }
        return 0;
      });
      for (const {group} of sorted) {
        if (relation || level+1===width) flat.push(group);
        else {
          if (depth<-(level+1)) flat.push(group);
          descend(group,level+1);
          if (depth>level+1) flat.push(group);
        }
      }
    };
    if (depth<0) flat.push(root);
    descend(root,0);
    if (depth>0) flat.push(root);
    return flat;
  };
  // Depth and work budgets guard the recursive hierarchy, even for a
  // specially shaped source with many dimensions and just one source row.
  if (rw>256 || cw>256 || (rw*rw+cw*cw)*active.length>api.maximumCells*16) return error('#NUM!');
  const rowGroups=axis(rows,rw,rTotal,rOrder),colGroups=axis(columns,cw,cTotal,cOrder);
  if ((rowGroups.length+cw+2)*(rw+colGroups.length*vw)>api.maximumCells) return error('#NUM!');
  const intersection=(left:Group,right:Group)=>{
    if (left.members===active) return right.members;
    if (right.members===active) return left.members;
    if (left.members.length>right.members.length) [left,right]=[right,left];
    const index=right.index??=new Set(right.members);
    return left.members.filter(i=>index.has(i));
  };
  const output:Matrix=[];
  const titles=(data:readonly (readonly Value[])[],caption:string)=>headers===3 ? itemAt(data, 0) : itemAt(data, 0).map((_,i)=>text(caption+' '+(i+1)));
  const blanks=()=>Array.from({length:rw},()=>text(''));
  if (pivot) {
    if (headers>1) output.push([...blanks(),...colGroups.flatMap((_,i)=>itemAt(values, 0).map((_,j)=>!i && !j ? itemAt(titles(columns,'列字段'), 0) : text('')))]);
    for(let i=0;i<cw;i++) output.push([...blanks(),...colGroups.flatMap(col=>itemAt(values, 0).map(()=>itemAt(col.label, i)))]);
  }
  if (headers>1) output.push([...titles(rows,'行字段'),...colGroups.flatMap(()=>titles(values,'值'))]);
  for(const row of rowGroups) {
    output.push([...row.label,...colGroups.flatMap(col=>{
      const members=intersection(row,col);
      if (!members.length) return itemAt(values, 0).map(()=>text(''));
      const total=!api.relativeAggregate?undefined:relative===0?col.members:relative===1?row.members:
        relative===3?intersection(row,col.parent??col):relative===4?intersection(row.parent??row,col):active;
      return itemAt(values, 0).map((_,i)=>aggregate(pick(members,i),total&&base(total,i)));
    })]);
  }
  return array(output);
}
