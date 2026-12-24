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
import { itemAt, isList } from '@mokrew/contracts/field-values';
// Queries operate on a typed, detached preview. Column names survive a
// different column order on refresh. Missing columns stop the refresh.
export type QueryValue=string|number|boolean|null;
export type QueryMatrix=QueryValue[][];
export type QueryType='text'|'number'|'integer'|'boolean'|'date';
export type QueryPivot={row:string;column?:string;value:string;op:'sum'|'count'|'countNums'|'average'|'min'|'max'};
export type QueryStep=
  | {kind:'type';column:string;type:QueryType}
  | {kind:'rename';column:string;name:string}
  | {kind:'move';column:string;to:'first'|'left'|'right'|'last'}
  | {kind:'remove'|'keep';columns:string[]}
  | {kind:'sort';column:string;descending:boolean}
  | {kind:'filter';column:string;test:'contains'|'equals'|'different'|'empty'|'nonempty'|'above'|'below';value:string}
  | {kind:'replace';column:string;find:string;replacement:string}
  | {kind:'rows';action:'keepTop'|'keepBottom'|'removeTop'|'removeBottom';count:number}
  | {kind:'nonempty'|'promote'|'demote'|'transpose'}
  | {kind:'unique';columns:string[]}
  | {kind:'fill';column:string;direction:'up'|'down'}
  | {kind:'format';column:string;style:'trim'|'lower'|'upper'}
  | {kind:'copy';column:string;name:string}
  | {kind:'split';column:string;delimiter:string}
  | {kind:'merge';columns:string[];delimiter:string;name:string}
  | {kind:'calculate';column:string;other:string;op:'+'|'-'|'*'|'/';name:string}
  | {kind:'condition';column:string;equals:string;yes:string;no:string;name:string}
  | {kind:'group';column:string;by:string;op:'count'|'sum'|'average'|'max'|'min';name:string}
  | {kind:'unpivot';columns:string[];attribute:string;value:string}
  | {kind:'pivot';column:string;value:string};

const blank=(v:QueryValue)=>v===null||v==='';
const text=(v:QueryValue)=>String(v??'');
function required(value:string){
  if(typeof value!=='string'||!value.trim())throw Error('请输入非空的列名。');
  return value;
}
function numeric(value:QueryValue){
  if(typeof value==='number')return value;
  if(typeof value!=='string'||!/^[-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(value.trim())||!Number.isFinite(Number(value)))
    throw Error('无法转换为数字。');
  return Number(value);
}
function convert(value:QueryValue,type:QueryType):QueryValue {
  if(value===null)return null;
  if(type==='text')return text(value);
  if(value==='')return null;
  if(type==='boolean'){
    if(/^(true|1|是)$/iu.test(text(value).trim()))return true;
    if(/^(false|0|否)$/iu.test(text(value).trim()))return false;
    throw Error('无法转换为逻辑值。');
  }
  if(type==='date'){
    const s=text(value).trim();
    if(!/^\d{4}-\d{2}-\d{2}$/u.test(s)||Number.isNaN(Date.parse(s))||new Date(s).toISOString().slice(0,10)!==s)
      throw Error('请输入有效的 YYYY-MM-DD 日期。');
    // The output boundary has no Date scalar. Keep dates as portable ISO text.
    return s;
  }
  if(type!=='integer'&&type!=='number')throw Error('无效的数据类型。');
  const n=numeric(value);
  if(type==='integer'&&!Number.isSafeInteger(n))throw Error('需要安全范围内的整数。');
  return n;
}

export function queryColumns(row: QueryValue[] | undefined): string[] {
  if(!isList(row)||!row.length)throw Error('查询至少需要一列。');
  const used=new Set<string>();
  if (!row.every(value=>typeof value==='string')) throw Error('查询首行需要非空列名。');
  for (const value of row) {
    if(!value.trim())throw Error('查询首行需要非空列名。');
    const normalized=value.trim().toLowerCase();
    if(used.has(normalized))throw Error('列名重复：'+value);
    used.add(normalized);
  }
  return row;
}
function verify(matrix:QueryMatrix){
  if(!isList(matrix))throw Error('无效的查询数据。');
  const fields=queryColumns(matrix[0]);
  for(let i=1;i<matrix.length;i++){
    const row=matrix[i];
    if(!isList(row)||row.length!==fields.length)throw Error('第 '+(i+1)+' 行的列数与表头不一致。');
    for(const value of row){
      if(value!==null&&typeof value!=='string'&&typeof value!=='boolean'&&!(typeof value==='number'&&Number.isFinite(value)))
        throw Error('第 '+(i+1)+' 行中存在无效单元格。');
    }
  }
  return fields;
}

// Use transformed field names here. The workbook's native PivotTable planner
// owns the aggregation, destination checks and cache construction.
export function queryPivot(matrix:QueryMatrix,selection?:QueryPivot):QueryPivot{
  const fields=verify(matrix);
  if(fields.length<2||matrix.length<2)throw Error('透视表需要至少两列和一行数据。');
  if(fields.length*matrix.length>50000)throw Error('透视表来源不能超过 50,000 个单元格。');
  if(fields.some(field=>field.length>255))throw Error('透视表字段名不能超过 255 个字符。');
  if(!selection){
    const numeric=fields.findIndex((_,col)=>matrix.some(row=>typeof row[col]==='number'));
    return {row:itemAt(fields, numeric===0?1:0),value:itemAt(fields, numeric<0?1:numeric),op:numeric<0?'count':'sum'};
  }
  const {row,value,column,op}=selection;
  const names=column===undefined?[row,value]:[row,column,value];
  if(names.some(name=>!fields.includes(name)))throw Error('找不到透视表来源字段，请重新选择。');
  if(new Set(names).size!==names.length)throw Error('行字段、列字段和值字段不能重复。');
  if(!['sum','count','countNums','average','min','max'].includes(op))throw Error('不支持此透视表汇总方式。');
  return {row,...(column===undefined?{}:{column}),value,op};
}

function execute(matrix:QueryMatrix,step:QueryStep):QueryMatrix{
  const names=queryColumns(matrix[0]),body=matrix.slice(1);
  // Enforce the local query result capacity before a sparse pivot or split
  // can expand to a much larger dense array. Larger inputs can be reduced.
  const expansion=(rows:number,columns:number)=>{
    if(rows*columns>Math.max(50000,matrix.length*names.length))
      throw Error('转换结果超过 50,000 个单元格，请先筛选数据。');
  };
  const index=(name:string)=>{
    const i=names.indexOf(name);
    if(i<0)throw Error('找不到列：'+name);
    return i;
  };
  const select=(columns:string[])=>{
    if(!isList(columns)||!columns.length||new Set(columns).size!==columns.length)throw Error('请选择不重复的列。');
    return columns.map(index);
  };
  const all=names.map((_,i)=>i);
  const project=(indices:number[])=>matrix.map(row=>indices.map(i=>itemAt(row, i)));
  // A persisted plan comes from the file. A missing column or invalid option
  // must not silently change another column or choose a default operation.
  const col=['keep','remove','rows','nonempty','promote','demote','transpose','unique','merge','unpivot'].includes(step.kind)
    ?-1:index('column' in step?required(step.column):'');
  const strings=(...values:unknown[])=>{
    if(values.some(v=>typeof v!=='string'))throw Error('无效的查询文本参数。');
  };
  const append=(name:string,compute:(row:QueryValue[])=>QueryValue)=>{
    expansion(matrix.length,names.length+1);
    return [[...names,required(name)],...body.map(row=>[...row,compute(row)])];
  };
  const update=(fn:(value:QueryValue)=>QueryValue)=>{
    body.forEach((row,k)=>{
      try{row[col]=fn(itemAt(row, col))}
      catch(e){throw Error(names[col]+' 第 '+(k+2)+' 行：'+(e instanceof Error?e.message:String(e)))}
    });
    return matrix;
  };
  switch(step.kind){
    case 'type':
      if(!['text','number','integer','boolean','date'].includes(step.type))throw Error('无效的数据类型。');
      return update(v=>convert(v,step.type));
    case 'rename':names[col]=required(step.name);return matrix;
    case 'move':{
      const to={first:0,last:names.length-1,left:Math.max(0,col-1),right:Math.min(names.length-1,col+1)}[step.to];
      if(typeof to!=='number')throw Error('无效的移动位置。');
      all.splice(col,1);all.splice(to,0,col);
      return project(all);
    }
    case 'keep':return project(select(step.columns));
    case 'remove':{
      const remove=new Set(select(step.columns));
      return project(all.filter(i=>!remove.has(i)));
    }
    case 'unique':{
      const subset=select(step.columns),seen=new Set<string>();
      return [names,...body.filter(row=>{
        const k=JSON.stringify(subset.map(i=>row[i]));
        if(seen.has(k))return false;
        seen.add(k);return true;
      })];
    }
    case 'sort':{
      if(typeof step.descending!=='boolean')throw Error('无效的排序方向。');
      const collator=new Intl.Collator('zh-CN',{numeric:true});
      body.sort((a,b)=>{
        const x=itemAt(a, col),y=itemAt(b, col);
        if(blank(x)||blank(y))return Number(blank(x))-Number(blank(y));
        return (step.descending?-1:1)*(typeof x==='number'&&typeof y==='number'?x-y:collator.compare(text(x),text(y)));
      });
      return [names,...body];
    }
    case 'filter':
      strings(step.value);
      return [names,...body.filter(row=>{
      const v=itemAt(row, col);
      switch(step.test){
        case 'empty':return blank(v);
        case 'nonempty':return !blank(v);
        case 'contains':return text(v).includes(step.value);
        case 'equals':return text(v)===step.value;
        case 'different':return text(v)!==step.value;
        case 'above':return !blank(v)&&numeric(v)>numeric(step.value);
        case 'below':return !blank(v)&&numeric(v)<numeric(step.value);
        default:throw Error('无效的筛选条件。');
      }
    })];
    case 'replace':
      strings(step.find,step.replacement);
      return update(value=>{
      if(text(value)!==step.find)return value;
      return convert(step.replacement,typeof value==='number'?'number':typeof value==='boolean'?'boolean':'text');
    });
    case 'rows':{
      const n=step.count;
      if(!Number.isSafeInteger(n)||n<0)throw Error('行数必须为非负整数。');
      switch(step.action){
        case 'removeTop':return [names,...body.slice(n)];
        case 'removeBottom':return [names,...body.slice(0,Math.max(0,body.length-n))];
        case 'keepTop':return [names,...body.slice(0,n)];
        case 'keepBottom':return [names,...body.slice(Math.max(0,body.length-n))];
        default:throw Error('无效的行操作。');
      }
    }
    case 'nonempty':return [names,...body.filter(row=>!row.every(blank))];
    case 'promote':{
      if(!body.length)throw Error('没有可提升为表头的数据行。');
      return [itemAt(body, 0).map(text),...body.slice(1)];
    }
    case 'demote':return [names.map((_,i)=>'Column'+(i+1)),...matrix];
    case 'transpose':{
      if(!body.length)throw Error('没有可转置的数据行。');
      return [body.map((_,i)=>'Column'+(i+1)),...all.map(i=>body.map(row=>itemAt(row, i)))];
    }
    case 'fill':{
      if(!['up','down'].includes(step.direction))throw Error('无效的填充方向。');
      let previous:QueryValue=null;
      for(const row of step.direction==='up'?body.reverse():body){
        const val=itemAt(row, col);
        if(!blank(val))previous=val;
        else if(previous!==null)row[col]=previous;
      }
      return matrix;
    }
    case 'format':
      if(!['trim','lower','upper'].includes(step.style))throw Error('无效的文本格式。');
      return update(v=>typeof v==='string'?
      step.style==='trim'?v.trim():step.style==='lower'?v.toLowerCase():v.toUpperCase():v);
    case 'copy':return append(step.name,row=>itemAt(row, col));
    case 'split':{
      if(typeof step.delimiter!=='string'||!step.delimiter)throw Error('请输入分隔符。');
      const pieces=body.map(row=>row[col]===null?[]:text(itemAt(row, col)).split(step.delimiter));
      const width=pieces.reduce((w,s)=>Math.max(w,s.length),1);
      expansion(matrix.length,names.length-1+width);
      const fields=Array.from({length:width},(_,i)=>step.column+'.'+(i+1));
      return [[...names.slice(0,col),...fields,...names.slice(col+1)],
        ...body.map((row,k)=>[...row.slice(0,col),...fields.map((_,i)=>itemAt(pieces, k)[i]??null),...row.slice(col+1)])];
    }
    case 'merge':{
      strings(step.delimiter);
      const cols=select(step.columns);
      if(cols.length<2)throw Error('合并列至少需要两列。');
      const keep=all.filter(i=>!cols.includes(i));
      return [[...keep.map(i=>itemAt(names, i)),required(step.name)],...body.map(row=>[
        ...keep.map(i=>itemAt(row, i)),cols.map(i=>text(itemAt(row, i))).join(step.delimiter)])];
    }
    case 'calculate':{
      const other=index(step.other);
      return append(step.name,row=>{
        if(blank(itemAt(row, col))||blank(itemAt(row, other)))return null;
        const x=numeric(itemAt(row, col)),y=numeric(itemAt(row, other));
        switch(step.op){
          case '+':return x+y;
          case '-':return x-y;
          case '*':return x*y;
          case '/':if(!y)throw Error('除数不能为零。');return x/y;
          default:throw Error('无效的计算方式。');
        }
      });
    }
    case 'condition':
      strings(step.equals,step.yes,step.no);
      return append(step.name,row=>text(itemAt(row, col))===step.equals?step.yes:step.no);
    case 'group':{
      if(!['count','sum','average','min','max'].includes(step.op))throw Error('无效的聚合方式。');
      const key=index(step.by);
      const grouped=new Map<QueryValue,{count:number;sum:number;max:number;min:number}>();
      for(const row of body){
        const k=itemAt(row, key);
        const stats=grouped.get(k)??{count:0,sum:0,min:Infinity,max:-Infinity};
        grouped.set(k,stats);
        if(step.op==='count'){stats.count++;continue}
        if(blank(itemAt(row, col)))continue;
        const x=numeric(itemAt(row, col));
        stats.count++;stats.sum+=x;stats.max=Math.max(stats.max,x);stats.min=Math.min(stats.min,x);
      }
      return [[step.by,required(step.name)],...Array.from(grouped,([k,s])=>[k,
        !s.count?null:step.op==='average'?s.sum/s.count:s[step.op]])];
    }
    case 'unpivot':{
      const columns=select(step.columns);
      const keep=all.filter(i=>!columns.includes(i));
      expansion(body.length*columns.length+1,keep.length+2);
      return [[...keep.map(i=>itemAt(names, i)),required(step.attribute),required(step.value)],
        ...body.flatMap(row=>columns.map(i=>[...keep.map(j=>itemAt(row, j)),itemAt(names, i),itemAt(row, i)]))];
    }
    case 'pivot':{
      const value=index(step.value);
      if(value===col)throw Error('透视列与值列必须不同。');
      const keep=all.filter(i=>i!==col&&i!==value);
      const fields=[...new Set(body.map(row=>required(text(itemAt(row, col)))))];
      const groups=new Map<string,{key:QueryValue[];values:Map<string,QueryValue>}>();
      for(const row of body){
        const key=keep.map(i=>itemAt(row, i)),id=JSON.stringify(key);
        const group=groups.get(id)??{key,values:new Map<string, QueryValue>()};
        const name=text(itemAt(row, col));
        if(group.values.has(name))throw Error('同一分组中的透视字段重复，请先分组聚合。');
        group.values.set(name,itemAt(row, value));groups.set(id,group);
      }
      expansion(groups.size+1,keep.length+fields.length);
      return [[...keep.map(i=>itemAt(names, i)),...fields],...Array.from(groups.values(),g=>[
        ...g.key,...fields.map(name=>g.values.get(name)??null)])];
    }
    default:throw Error('未知查询步骤。');
  }
}

export function transformQuery(matrix:QueryMatrix,steps:QueryStep[]):QueryMatrix{
  verify(matrix);
  let result=matrix.map(row=>row.slice());
  for(const [n,step] of steps.entries()){
    try{
      result=execute(result,step);
      verify(result);
    }catch(e){throw Error('步骤 '+(n+1)+'：'+(e instanceof Error?e.message:String(e)))}
  }
  return result;
}
