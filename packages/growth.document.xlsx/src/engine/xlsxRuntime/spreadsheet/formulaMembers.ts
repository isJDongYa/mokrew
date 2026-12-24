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
// Field operations on calculation values. Field maps never point to mutable
// worksheet cells. A method returns a copy and does not alter its receiver.
import type { FormulaValue as Value } from './calculationTypes.js';
type Runtime = {
  error:(code:string)=>Value; text:(value:string)=>Value; array:(rows:Value[][])=>Value;
  boolean:(value:boolean)=>Value; toText:(arg:Value)=>string; toNumber:(arg:Value)=>number|undefined;
  withPreferredFormat:(value:Value,format?:Value)=>Value; maximumCells:number;
};

function rows(value:Value):readonly (readonly Value[])[] {
  return value.kind==='array' ? value.rows : [[value]];
}

function setFields(target:Value, pairs:Value[], api:Runtime):Value {
  const fields=new Map(target.fields),fieldNames=new Map(target.fieldNames);
  const put=(key:Value,field:Value)=>{
    if (key.kind==='error') return key;
    const name=api.toText(key);
    if (!name || name.length>255 || ['sparse','lambda'].includes(field.kind)) return api.error('#VALUE!');
    fields.set(name.toLowerCase(),field);
    fieldNames.set(name.toLowerCase(),name);
    return undefined;
  };
  for(let i=0;i<pairs.length;i+=2) {
    const names=itemAt(pairs, i), values=itemAt(pairs, i+1);
    if (names.kind!=='array') {
      const issue=put(names,values);
      if (issue) return issue;
      continue;
    }
    const data=rows(values);
    if (names.rows.length!==data.length) return api.error('#VALUE!');
    for(const [r,line] of names.rows.entries()) {
      if (itemAt(data, r).length!==line.length) return api.error('#VALUE!');
      for(const [c,name] of line.entries()) {
        const issue=put(name,itemAt(itemAt(data, r), c));
        if (issue) return issue;
      }
    }
  }
  return {...target,fields,fieldNames};
}

export function localEntity(label:Value, pairs:Value[], api:Runtime):Value {
  if (label.kind==='error') return label;
  if (!pairs.length || pairs.length%2 || pairs.length>252) return api.error('#VALUE!');
  return setFields({kind:'entity',value:api.toText(label)},pairs,api);
}

function inspectFields(name:string, target:Value, args:Value[], api:Runtime):Value {
  const {error,array,text}=api;
  if (!target.fields) return error('#VALUE!');
  if (!target.fields.size) return error('#FIELD!');
  const selected=args.length?args.flatMap(arg=>rows(arg).flat()):
    [...target.fieldNames?.values() ?? target.fields.keys()].sort((a,b)=>a.localeCompare(b,'und',{sensitivity:'accent'})).map(text);
  if (selected.length*(name==='GETFIELDS'?2:1)>api.maximumCells) return error('#CALC!');
  const result:Value[][]=[];
  for(const key of selected) {
    if (key.kind==='error') return key;
    const label=api.toText(key);
    const field=target.fields.get(label.toLowerCase());
    if (!field) return error('#FIELD!');
    if (name==='GETFIELDNAMES') result.push([text(label)]);
    else if (name==='GETFIELDVALUES' && selected.length===1 && field.kind==='array') return field;
    else {
      if (field.kind==='array') return error('#CALC!');
      result.push(name==='GETFIELDS'?[text(label),field]:[field]);
    }
  }
  return array(result);
}

function applyMember(name:string,target:Value,args:Value[],api:Runtime):Value {
  const {error,toText,toNumber}=api;
  if(target.kind==='error') return target;
  if(!['entity','number','text','boolean'].includes(target.kind)) return error('#VALUE!');
  const first=args[0];
  if (first?.kind==='error') return first;
  switch(name) {
    case 'GETFIELDS':
    case 'GETFIELDNAMES':
    case 'GETFIELDVALUES':return inspectFields(name,target,args,api);
    case 'HASFIELD':return first && target.fields ? api.boolean(target.fields.has(toText(first).toLowerCase())) : error('#VALUE!');
    case 'SETFIELDS':return setFields(target,args,api);
    case 'REMOVEFIELDS':{
      if (!target.fields) return target;
      const fields=new Map(target.fields),fieldNames=new Map(target.fieldNames);
      for (const key of args.flatMap(v=>rows(v).flat())) {
        if (key.kind==='error') return key;
        const label=toText(key).toLowerCase();
        fields.delete(label);
        fieldNames.delete(label);
      }
      if (!fields.size && target.kind!=='entity') {
        const {fields:removed,fieldNames:names,...plain}=target;
        return plain;
      }
      return {...target,fields,fieldNames};
    }
    case 'SETENTITYTEXT':
      return first && target.kind==='entity' && !target.linked ? {...target,value:toText(first)} : error('#VALUE!');
    case 'SETICON':{
      if (!first || first.kind==='blank') {
        const {iconIndex:removed,...value}=target;
        return value;
      }
      const id=Math.trunc(toNumber(first)??NaN);
      if (!Number.isFinite(id)) return error('#VALUE!');
      return {...target,iconIndex:id<1||id>550?1:id};
    }
    case 'SETNUMBERFORMAT':return api.withPreferredFormat(target,first);
    case 'FIELDVALUE':return first ? target.fields?.get(toText(first).toLowerCase())??error('#FIELD!') : error('#VALUE!');
    default:return error('#VALUE!');
  }
}

export function entityMember(name:string,target:Value,args:Value[],api:Runtime):Value {
  if (args.length>255 || name==='GETFIELDNAMES' && args.length ||
      ['FIELDVALUE','HASFIELD','SETENTITYTEXT'].includes(name) && args.length!==1 ||
      name==='REMOVEFIELDS' && !args.length || name==='SETFIELDS' && (!args.length || args.length%2) ||
      ['SETICON','SETNUMBERFORMAT'].includes(name) && args.length>1) return api.error('#VALUE!');
  const pairwise=['HASFIELD','SETENTITYTEXT','SETICON','SETNUMBERFORMAT'].includes(name);
  if (target.kind!=='array' && !(pairwise && args[0]?.kind==='array')) return applyMember(name,target,args,api);
  // A single field can be read from every record of a spilled array.
  if (name==='GETFIELDNAMES'||name==='GETFIELDS'||name==='GETFIELDVALUES'&&args.length!==1)
    return api.error('#VALUE!');
  const input=rows(target),params=pairwise&&args[0]?rows(args[0]):undefined;
  const h=Math.max(input.length,params?.length??0),w=Math.max(itemAt(input, 0).length,params?.[0]?.length??0);
  if (h*w>api.maximumCells) return api.error('#CALC!');
  const at=(matrix:readonly (readonly Value[])[],i:number,j:number)=>{
    const line=matrix[matrix.length===1?0:i];
    return line?.[line.length===1?0:j]??api.error('#N/A');
  };
  return api.array(Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>{
    const value=applyMember(name,at(input,i,j),params?[at(params,i,j)]:args,api);
    // A single selection still produces a one-row array for a scalar
    // receiver. Flatten only this singleton when mapping a spilled column.
    if (name==='GETFIELDVALUES' && value.kind==='array' &&
        value.rows.length===1 && itemAt(value.rows, 0).length===1) return itemAt(itemAt(value.rows, 0), 0);
    return value.kind==='array'?api.error('#CALC!'):value;
  })));
}
