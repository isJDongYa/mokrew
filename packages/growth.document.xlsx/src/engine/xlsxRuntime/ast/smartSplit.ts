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
import { isList } from '../spreadsheet/array.js';
type Category='digit'|'latin'|'han';
type SmartSplit={mode:'automatic'|'keyword'|'kind';kinds?:Category[];keywords?:string[];keep?:boolean;before?:boolean;joined?:number[]};

const category=(c:string):Category|undefined=>/\p{Decimal_Number}/u.test(c)?'digit':
  /\p{Script=Latin}/u.test(c)?'latin':/\p{Script=Han}/u.test(c)?'han':undefined;

// Attach punctuation between different character classes to the following
// group. Retain punctuation inside a single class and never discard source text.
function automatic(text:string){
  const tokens:string[]=[];
  let start=0,index=0,end=0,previous:Category|undefined;
  for(const c of text){
    const type=category(c);
    if(type){
      if(previous&&previous!==type){
        tokens.push(text.slice(start,end));
        start=end;
      }
      end=index+c.length;
      previous=type;
    }
    index+=c.length;
  }
  tokens.push(text.slice(start));
  return tokens;
}

export function smartSplitter(settings:SmartSplit){
  const {mode,kinds=[],keywords=[],keep=true,before=false,joined=[]}=settings;
  if(!isList(joined)||joined.length>16383||joined.some(n=>!Number.isInteger(n)||n<1||n>16383))
    throw new TypeError('Invalid smart split boundaries');
  const skip=new Set(joined);
  function grouped(text:string){
    const parts=automatic(text);
    if(!skip.size)return parts;
    return parts.reduce<string[]>((output,part,i)=>{
      if(skip.has(i))output[output.length-1]+=part;
      else output.push(part);
      return output;
    },[]);
  }
  if(mode==='automatic')return grouped;
  if(mode==='kind'){
    if(!isList(kinds)||kinds.length>3||kinds.some(v=>!['digit','han','latin'].includes(v)))
      throw new TypeError('Invalid smart split character class');
    return (text:string)=>{
      const tokens:string[]=[];
      let index=0,start=0,prev:Category|undefined;
      for(const c of text){
        const type=category(c);
        if(prev&&prev!==type&&kinds.includes(prev)){
          tokens.push(text.slice(start,index));
          start=index;
        }
        prev=type;
        index+=c.length;
      }
      tokens.push(text.slice(start));
      return tokens;
    };
  }
  if(mode!=='keyword'||!isList(keywords)||keywords.length>5||
      keywords.some(v=>typeof v!=='string'||!v.length||v.length>256)||
      typeof keep!=='boolean'||typeof before!=='boolean')throw new TypeError('Invalid smart split keyword options');
  const terms=keywords.slice().sort((a,b)=>b.length-a.length);
  return (text:string)=>{
    const tokens:string[]=[];
    let start=0;
    for(let index=0;index<text.length;){
      const match=terms.find(v=>text.startsWith(v,index));
      if(!match){index++;continue}
      const edge=keep&&!before?index+match.length:index;
      if(edge>start||!keep)tokens.push(text.slice(start,edge));
      index+=match.length;
      start=keep?edge:index;
    }
    if(start<text.length||!tokens.length||!keep)tokens.push(text.slice(start));
    return tokens;
  };
}
