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
export type ScalarLiteral = { kind: 'blank' } | { kind:'error'; code:string } | { kind:'number'; value:number }
  | { kind:'boolean'; value:boolean } | { kind:'text'; value:string };
import type { FormulaValue as Value } from './calculationTypes.js';
type Values = {
  number: (value:number) => Value;
  error: (code:string) => Value;
  array: (rows:readonly (readonly Value[])[]) => Value;
  numeric: (value:Value) => number | undefined;
  boolean: (value:Value) => boolean;
  maximumCells: number;
};

const arities: Record<string, readonly [number,number]> = { TEXTSPLIT:[2,6], FILTER:[2,3], SEQUENCE:[1,4], SORT:[1,4], UNIQUE:[1,3],
  SORTBY:[2,255], TAKE:[2,3], DROP:[2,3], CHOOSEROWS:[2,255], CHOOSECOLS:[2,255], VSTACK:[1,255], HSTACK:[1,255],
  TOCOL:[1,3], TOROW:[1,3], WRAPROWS:[2,3], WRAPCOLS:[2,3], EXPAND:[2,4] };
export const dynamicXlsxFunctions = new Set(Object.keys(arities));

export function valueRows(value: Value): readonly (readonly Value[])[] {
  return value.kind === 'array' ? value.rows : [[value]];
}

export function evaluateXlsxDynamicArray(name:string, args:Value[], api:Values): Value {
  const count = arities[name];
  if (!count || args.length < count[0] || args.length > count[1]) return api.error('#VALUE!');
  const first = itemAt(args, 0);
  const values = valueRows(first);
  const optional = (i:number) => args[i] && valueRows(args[i])[0]?.[0];
  const arg = (i:number, fallback:number) => {
    const value = optional(i);
    return !value || value.kind === 'blank' ? fallback : api.numeric(value);
  };
  if (first.kind === 'error') return first;
  if (name === 'SEQUENCE') {
    const dimensions = [arg(0,1),arg(1,1)];
    const [rows,cols] = dimensions.map(value => value === undefined ? 0 : Math.trunc(value));
    const start = arg(2,1);
    const step = arg(3,1);
    if (rows === undefined || cols === undefined || start === undefined || step === undefined || rows <= 0 || cols <= 0) return api.error('#VALUE!');
    if (rows * cols > api.maximumCells) return api.error('#SPILL!');
    return api.array(Array.from({length:rows}, (_,row) => Array.from({length:cols}, (_,col) => {
      const value = start + (row * cols + col) * step;
      return Number.isFinite(value) ? api.number(value) : api.error('#NUM!');
    })));
  }
  const rows = values.length;
  const cols = values[0]?.length ?? 0;
  if (!rows || !cols || rows * cols > api.maximumCells) return api.error('#CALC!');
  if (name === 'DROP') {
    const r=Math.trunc(arg(1,0) ?? NaN), c=Math.trunc(arg(2,0) ?? NaN);
    if(!Number.isFinite(r)||!Number.isFinite(c)) return api.error('#VALUE!');
    if(Math.abs(r)>=rows || Math.abs(c)>=cols) return api.error('#CALC!');
    const trim=<T>(items:readonly T[],n:number)=>n<0 ? items.slice(0,n) : items.slice(n);
    return api.array(trim(values,r).map(row=>trim(row,c)));
  }
  if (name === 'TAKE') {
    const r = Math.trunc(arg(1,rows) ?? NaN);
    const c = Math.trunc(arg(2,cols) ?? NaN);
    if (!Number.isFinite(r) || !Number.isFinite(c)) return api.error('#VALUE!');
    if (!r || !c) return api.error('#CALC!');
    const take = <T>(list:readonly T[],n:number) => n < 0 ? list.slice(n) : list.slice(0,n);
    return api.array(take(values,r).map(row=>take(row,c)));
  }
  if (name === 'CHOOSECOLS' || name==='CHOOSEROWS') {
    const indices = args.slice(1).flatMap(v=>valueRows(v).flat()).map(v=>Math.trunc(api.numeric(v) ?? NaN));
    if (name==='CHOOSEROWS') {
      if(indices.some(i=>!i||Math.abs(i)>rows)) return api.error('#VALUE!');
      if(indices.length*cols>api.maximumCells) return api.error('#SPILL!');
      return api.array(indices.map(i=>itemAt(values, i>0 ? i-1 : rows+i).slice()));
    }
    if (indices.some(i=>!i || Math.abs(i)>cols)) return api.error('#VALUE!');
    if (indices.length*rows>api.maximumCells) return api.error('#SPILL!');
    return api.array(values.map(row=>indices.map(i=>itemAt(row, i>0 ? i-1 : cols+i))));
  }
  if (name === 'HSTACK' || name === 'VSTACK') {
    const vertical = name === 'VSTACK';
    const blocks = args.map(valueRows);
    const widths = blocks.map(block=>itemAt(block, 0).length);
    const heights = blocks.map(block=>block.length);
    const sum = (list:number[])=>list.reduce((n,v)=>n+v,0);
    const width = vertical ? Math.max(...widths) : sum(widths);
    const height = vertical ? sum(heights) : Math.max(...heights);
    if (width*height>api.maximumCells) return api.error('#SPILL!');
    const pad = api.error('#N/A');
    return api.array(vertical ? blocks.flatMap(block=>block.map(row=>[...row,...Array<typeof pad>(width-row.length).fill(pad)]))
      : Array.from({length:height},(_,i)=>blocks.flatMap((block,j)=>block[i] ?? Array<typeof pad>(itemAt(widths, j)).fill(pad))));
  }
  if (name === 'EXPAND') {
    const height = Math.trunc(arg(1,rows) ?? NaN);
    const width = Math.trunc(arg(2,cols) ?? NaN);
    if (!(height>=rows && width>=cols)) return api.error('#VALUE!');
    if (width*height>api.maximumCells) return api.error('#SPILL!');
    const pad = optional(3) ?? api.error('#N/A');
    return api.array(Array.from({length:height},(_,i)=>Array.from({length:width},(_,j)=>values[i]?.[j] ?? pad)));
  }
  if (name === 'TOCOL' || name === 'TOROW') {
    const ignore = arg(1,0);
    if (ignore === undefined || !Number.isInteger(ignore) || ignore<0 || ignore>3) return api.error('#VALUE!');
    const byColumn=optional(2);
    const list = (byColumn && api.boolean(byColumn) ? transpose(values) : values).flat()
      .filter(item=>!(item.kind==='blank' && (ignore&1) || item.kind==='error' && (ignore&2)));
    if (!list.length) return api.error('#CALC!');
    return api.array(name==='TOCOL' ? list.map(v=>[v]) : [list]);
  }
  if (name === 'WRAPROWS' || name === 'WRAPCOLS') {
    if (rows>1 && cols>1) return api.error('#VALUE!');
    const count = Math.trunc(arg(1,0) ?? NaN);
    if (!(count>0)) return api.error('#NUM!');
    const list = values.flat();
    const width = Math.min(count,list.length);
    const height = Math.ceil(list.length/width);
    if (width*height>api.maximumCells) return api.error('#SPILL!');
    const pad = optional(2) ?? api.error('#N/A');
    const result = Array.from({length:height},(_,i)=>Array.from({length:width},(_,j)=>list[i*width+j] ?? pad));
    return api.array(name==='WRAPCOLS' ? transpose(result) : result);
  }
  if (name === 'SORTBY') {
    let horizontal:boolean|undefined;
    const levels:{keys:Value[]; order:number}[] = [];
    for (let i=1; i<args.length; i+=2) {
      const keys = valueRows(itemAt(args, i));
      const order = arg(i+1,1);
      const byColumn = keys.length===1 && itemAt(keys, 0).length===cols;
      if (!byColumn && (keys.length!==rows || itemAt(keys, 0).length!==1)
          || horizontal!==undefined && horizontal!==byColumn || order!==1 && order!==-1) return api.error('#VALUE!');
      horizontal = byColumn;
      levels.push({keys:keys.flat(),order});
    }
    const source = horizontal ? transpose(values) : values;
    const result = source.map((_,i)=>i).sort((a,b)=>{
      for (const level of levels) {
        const order = compareSort(itemAt(level.keys, a),itemAt(level.keys, b),level.order);
        if (order) return order;
      }
      return a-b;
    }).map(i=>itemAt(source, i));
    return api.array(horizontal ? transpose(result) : result);
  }
  if (name === 'FILTER') {
    const include = valueRows(itemAt(args, 1));
    const vertical = include.length === rows && include[0]?.length === 1;
    const horizontal = include.length === 1 && include[0]?.length === cols;
    if (!vertical && !horizontal) return api.error('#VALUE!');
    const flags = include.flat();
    const failure = flags.find(value => value.kind === 'error');
    if (failure) return failure;
    const enabled = flags.map(value => booleanMask(value,api));
    if (enabled.includes(undefined)) return api.error('#VALUE!');
    if (!enabled.some(Boolean)) return args[2] ?? api.error('#CALC!');
    return api.array(vertical ? values.filter((_row,index) => enabled[index])
      : values.map(row => row.filter((_item,index) => enabled[index])));
  }
  const byArgument = optional(name === 'SORT' ? 3 : 1);
  if (byArgument?.kind === 'error') return byArgument;
  const byColumn = byArgument && api.boolean(byArgument);
  const entries = byColumn ? transpose(values) : values;
  const finish = (data:readonly (readonly Value[])[]) => api.array(byColumn ? transpose(data) : data);
  if (name === 'SORT') {
    const id = arg(1,1);
    const order = arg(2,1);
    if (id===undefined || !Number.isInteger(id) || id < 1 || id > (byColumn ? rows : cols) || (order !== 1 && order !== -1)) return api.error('#VALUE!');
    return finish(entries.slice().sort((a,b) => compareSort(itemAt(a, id - 1),itemAt(b, id - 1),order)));
  }
  const uniqueArgument = optional(2);
  if (uniqueArgument?.kind === 'error') return uniqueArgument;
  const onlyOnce = uniqueArgument && api.boolean(uniqueArgument);
  const key = (cells:readonly Value[]) => JSON.stringify(cells.map(item => item.kind === 'text'
    ? ['text',item.value.toLocaleLowerCase('und')] : item.kind === 'error' ? ['error',item.code]
      : item.kind === 'blank' ? [item.kind] : [item.kind,item.value]));
  const groups = Map.groupBy(entries,key);
  const distinct = [...groups.values()].filter(group => !onlyOnce || group.length === 1).map(group => itemAt(group, 0));
  return distinct.length ? finish(distinct) : api.error('#CALC!');
}

function booleanMask(value:Value, api:Values) {
  if (value.kind === 'text') {
    if (/^TRUE$/iu.test(value.value)) return true;
    if (/^FALSE$/iu.test(value.value)) return false;
    return undefined;
  }
  return api.boolean(value);
}

function transpose(values:readonly (readonly Value[])[]): Value[][] {
  return itemAt(values, 0).map((_cell,index) => values.map(row => itemAt(row, index)));
}

const sortRank:Record<Value['kind'],number> = { number:0, text:1, boolean:2, error:3, blank:4,
  array:NaN, sparse:NaN, entity:NaN, lambda:NaN, reference:NaN };
function compareSort(a:Value,b:Value,order:number):number {
  if (a.kind === 'blank' || b.kind === 'blank') return sortRank[a.kind] - sortRank[b.kind];
  const type = sortRank[a.kind] - sortRank[b.kind];
  if (type) return type * order;
  let result = 0;
  if (a.kind === 'number' && b.kind === 'number') result = a.value - b.value;
  if (a.kind === 'text' && b.kind === 'text') result = a.value.localeCompare(b.value,'und',{sensitivity:'base'});
  if (a.kind === 'boolean' && b.kind === 'boolean') result = Number(a.value)-Number(b.value);
  return result * order;
}
