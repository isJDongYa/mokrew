import { Script } from 'node:vm';
import { valueRows, type Scalar, type Value } from './formulaDynamicArrays.js';
import { sumNumbers } from '../ast/accumulator.js';

type Matrix=Scalar[][];
type Runtime={
  scalar:(v:Value)=>Scalar;
  toNumber:(v:Scalar)=>number|undefined;
  toText:(v:Scalar)=>string;
  toBoolean:(v:Scalar)=>boolean;
  compare:(a:Scalar,b:Scalar)=>number;
  number:(n:number)=>Scalar;
  boolean:(v:boolean)=>Scalar;
  text:(s:string)=>Scalar;
  error:(s:string)=>Scalar;
  array:(v:Matrix)=>Value;
  maximumCells:number;
  aggregate?:(rows:Matrix)=>Scalar;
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
      out+=chars[d]!+(units[part.length-i-2]??'');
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
        const hits:Scalar[]=[];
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
    return boundedMatch.runInNewContext({scan},{timeout:100,contextCodeGeneration:{strings:false,wasm:false}});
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
    const extra=to[i]??to[0]!;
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
  const [min,max]=bounds[name]!;
  const invalid=()=>error('#VALUE!');
  if (args.length<min||args.length>max) return invalid();
  const arg=(i:number)=>args[i] ? scalar(args[i]!) : undefined;
  const num=(i:number,fallback=NaN)=>arg(i)?toNumber(arg(i)!)??NaN:fallback;
  const str=(i:number)=>arg(i)?toText(arg(i)!):'';
  const grid=(i:number)=>args[i]?valueRows(args[i]!):[];
  const rows=grid(0);
  const width=rows[0]?.length??0;
  if (name==='BOOKNAME') return api.documentPath ? text(api.documentPath.split(/[\\/]/u).at(-1)!) : error('#N/A');
  if (name==='SHEETSNAME') {
    if (!api.sheetNames?.length) return invalid();
    if (args[2]) return error('#N/A');
    const names=api.sheetNames.map(text);
    return array(num(1,0) ? names.map(n=>[n]) : [names]);
  }
  if (name==='GROUPBY'||name==='PIVOTBY') return groupTable(name==='PIVOTBY',args,api);
  if (name==='ARRAYTOTEXT'||name==='VALUETOTEXT') {
    if (name==='ARRAYTOTEXT' && args[0]?.kind==='error') return args[0];
    const mode=num(1,0);
    if (!rows.length || ![0,1].includes(mode)) return invalid();
    const stringify=(v:Scalar)=>mode && v.kind==='text' ? '"'+v.value.replaceAll('"','""')+'"' : toText(v);
    if (name==='VALUETOTEXT') return text(stringify(arg(0)!));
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
    return array(Array.from({length:rows.length*down},(_,i)=>Array.from({length:width*across},(_,j)=>rows[i%rows.length]![j%width]!)));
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
    try { return text(encodeURIComponent(str(0)).replace(/[!'()*]/gu,c=>'%'+c.charCodeAt(0).toString(16).toUpperCase())) }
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
  const at=(i:number)=>args[i] ? valueRows(args[i]!) : [];
  const option=(i:number,def:number)=>args[i]?toNumber(scalar(args[i]!))??NaN:def;
  const rows=at(0),columns=pivot?at(1):[],values=at(pivot?2:1);
  const mask=at(pivot?9:6).flat();
  const rw=rows[0]?.length??0,cw=columns[0]?.length??0,vw=values[0]?.length??0;
  if (!aggregate || !rw || !vw || pivot && (!cw || columns.length!==rows.length) ||
      values.length!==rows.length || mask.length && mask.length!==rows.length) return invalid();
  const headers=option(pivot?4:3,values.length>1 && values[0]![0]!.kind==='text' && values[1]![0]!.kind==='number' ? 1 : 0);
  const rTotal=option(pivot?5:4,1),cTotal=pivot ? option(7,1) : 0;
  const rOrder=option(pivot?6:5,1),cOrder=pivot ? option(8,1) : 1;
  if (![0,1,2,3].includes(headers) || ![-1,0,1].includes(rTotal) || ![-1,0,1].includes(cTotal) ||
      !Number.isInteger(rOrder) || !rOrder || Math.abs(rOrder)>rw+vw ||
      !Number.isInteger(cOrder) || !cOrder || Math.abs(cOrder)>cw+vw) return invalid();
  type Group={label:Scalar[];members:Matrix;cells:Map<Group,Matrix>};
  const create=(label:Scalar[]):Group=>({label,members:[],cells:new Map()});
  const group=(groups:Map<string,Group>,fields:Scalar[])=>{
    const id=JSON.stringify(fields.map(v=>v.kind==='text'?v.value.toLowerCase():v));
    let result=groups.get(id);
    if (!result) groups.set(id,result=create(fields));
    return result;
  };
  const total=(width:number)=>create(Array.from({length:width},(_,i)=>text(i?'':'总计')));
  const left=new Map<string,Group>(),top=new Map<string,Group>();
  const totalRow=total(rw),totalColumn=total(cw);
  for(let i=headers%2;i<rows.length;i++) {
    if (mask.length && !api.toBoolean(mask[i]!)) continue;
    const row=group(left,rows[i]!),col=group(top,columns[i]??[]);
    const bucket=row.cells.get(col)??[];
    bucket.push(values[i]!);
    row.cells.set(col,bucket);
    row.members.push(values[i]!);
    col.members.push(values[i]!);
    totalRow.members.push(values[i]!);
  }
  if (!left.size) return error('#CALC!');
  if ((left.size+4)*(rw+(top.size+1)*vw)>api.maximumCells) return error('#NUM!');
  const calculate=(members:Matrix,i:number)=>members.length?aggregate(members.map(r=>[r[i]!])):text('');
  const arrange=(groups:Map<string,Group>,order:number,summary:Group,position:number)=>{
    const items=Array.from(groups.values(),g=>{
      const index=Math.abs(order)-1;
      return {g,key:g.label[index]??calculate(g.members,index-g.label.length)};
    });
    items.sort((a,b)=>Math.sign(order)*compare(a.key,b.key));
    const sorted=items.map(item=>item.g);
    if (position>0) sorted.push(summary);
    if (position<0) sorted.unshift(summary);
    return sorted;
  };
  const rowGroups=arrange(left,rOrder,totalRow,rTotal),colGroups=arrange(top,cOrder,totalColumn,cTotal);
  const output:Matrix=[];
  const titles=(data:Matrix,caption:string)=>headers===3 ? data[0]! : data[0]!.map((_,i)=>text(caption+' '+(i+1)));
  const blanks=()=>Array.from({length:rw},()=>text(''));
  if (pivot) {
    if (headers>1) output.push([...blanks(),...colGroups.flatMap((_,i)=>values[0]!.map((_,j)=>!i && !j ? titles(columns,'列字段')[0]! : text('')))]);
    for(let i=0;i<cw;i++) output.push([...blanks(),...colGroups.flatMap(col=>values[0]!.map(()=>col.label[i]!))]);
  }
  if (headers>1) output.push([...titles(rows,'行字段'),...colGroups.flatMap(()=>titles(values,'值'))]);
  for(const row of rowGroups) {
    output.push([...row.label,...colGroups.flatMap(col=>{
      const data=col===totalColumn ? row.members : row===totalRow ? col.members : row.cells.get(col)??[];
      return values[0]!.map((_,i)=>calculate(data,i));
    })]);
  }
  return array(output);
}
