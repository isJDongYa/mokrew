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
// Pivot operands are field / item captions, never cell addresses. Compile once
// per transaction and evaluate against the aggregates for each output cell.
type Expr=(values:ReadonlyMap<string,number>)=>number;
const key=(value:string)=>value.toLocaleLowerCase('und');
const binary:Record<string,(a:number,b:number)=>number>={
  '+':(a,b)=>a+b,'-':(a,b)=>a-b,'*':(a,b)=>a*b,'/':(a,b)=>a/b,'^':(a,b)=>a**b,
};
const sum=(values:number[])=>values.reduce((l,r)=>l+r,0);
const functions:Record<string,(args:number[])=>number>={
  SUM:sum,MIN:a=>Math.min(...a),MAX:a=>Math.max(...a),
  AVERAGE:a=>sum(a)/a.length,ABS:a=>a.length===1?Math.abs(itemAt(a, 0)):NaN,
  ROUND:([n,d=0,...rest])=>n===undefined||rest.length||!Number.isInteger(d)||Math.abs(d)>15?NaN:
    Math.sign(n)*Math.round(Math.abs(n)*10**d)/10**d,
};

export function compilePivotExpression(formula:string,operands:string[],axis?:string){
  const input=formula.trim().replace(/^=/u,'').trim();
  if(!input.length||input.length>2048)throw new Error('请填写 1 到 2048 个字符的公式。');
  const names=new Map(operands.map(name=>[key(name),name]));
  if(names.size!==operands.length)throw new Error('字段或项目重名，无法解析公式。');
  let index=0,depth=0,count=0;
  const invalid=():never=>{throw new Error('无法解析透视公式，第 '+(index+1)+' 个字符。')};
  const peek=()=>{while(/\s/u.test(input[index]??''))index++;return input[index]??''};
  const eat=(s:string)=>{if(peek()!==s)return false;index++;return true};
  const refs=new Set<string>();
  const replacements:{start:number;end:number;value:string}[]=[];
  const quoted=(s:string)=>/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(s)?s:"'"+s.replace(/'/gu,"''")+"'";
  function atom():Expr{
    if(++count>256||++depth>40)throw new Error('透视公式过于复杂。');
    try{
      if(eat('+'))return atom();
      if(eat('-')){const a=atom();return m=>-a(m)}
      if(eat('(')){const a=expression(0);if(!eat(')'))invalid();return a}
      const start=input.slice(index);
      const n=/^(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?/u.exec(start);
      if(n){index+=n[0].length;const value=Number(n[0]);return ()=>value}
      const token=/^(?:'((?:[^']|'')+)'|\[([^\]]+)\]|([\p{L}_][\p{L}\p{N}_.]*))/u.exec(start);
      if(!token)return invalid();
      index+=token[0].length;
      const offset=index-token[0].length;
      let caption=token[1]?.replace(/''/gu,"'")??token[2]??token[3]??'';
      if(token[3]&&eat('(')){
        const op=functions[caption.toUpperCase()];
        if(!op)throw new Error('暂不支持透视函数 '+caption);
        const args:Expr[]=[];
        do{args.push(expression(0))}while(eat(','));
        if(!eat(')'))invalid();
        return m=>op(args.map(fn=>fn(m)));
      }
      if(axis&&caption===axis&&eat('[')){
        const part=/^((?:[^\]']|'[\[\]'])+)\]/u.exec(input.slice(index));
        if(!part)return invalid();
        caption=itemAt(part,1).replace(/'([\[\]'])/gu,(_,c: string)=>c);
        index+=part[0].length;
      }
      const name=names.get(key(caption));
      if(name===undefined)throw new Error('未知的字段、项目或前向引用 '+caption);
      if(axis)replacements.push({start:offset,end:index,value:quoted(axis)+'['+name.replace(/[\[\]']/gu,c=>"'"+c)+']'});
      refs.add(name);
      return m=>m.get(name)??0;
    }finally{depth--}
  }
  function expression(min:number):Expr{
    let result=atom();
    if(eat('%')){const previous=result;result=m=>previous(m)/100}
    for(;;){
      const op=peek(),rank=op==='^'?3:op==='*'||op==='/'?2:op==='+'||op==='-'?1:-1;
      if(rank<min)return result;
      index++;
      const left=result,right=expression(rank+1);
      const operation=binary[op];
      if (!operation) throw new Error('Unknown pivot operation');
      result=m=>operation(left(m),right(m));
    }
  }
  const expr=expression(0);
  if(peek())invalid();
  let stored=input;
  for(const part of replacements.reverse())stored=stored.slice(0,part.start)+part.value+stored.slice(part.end);
  return {formula:stored,refs,evaluate:(values:ReadonlyMap<string,number>)=>{
    const result=expr(values);
    if(!Number.isFinite(result))throw new Error('透视公式结果无效，请检查除数及数值范围。');
    return result;
  }};
}
