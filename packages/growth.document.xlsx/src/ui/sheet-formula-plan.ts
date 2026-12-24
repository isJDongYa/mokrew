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
import type { SingleEdit } from './sheet-workbench.js';
import { sheetColumn, sheetAddress, sheetRange, sheetLimits } from '@mokrew/document/sheet-layout';
import { parseXlsxFormula, visitXlsxFormula } from '@mokrew/document/xlsx/formula-language';
import { xlsxSerialToDateTime } from '@mokrew/xlsx-shared/date-serial';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { parseSheetDateEntry } from './sheet-date-entry.js';

type Read=(request:Fields)=>Promise<Fields>;
type Label=(zh:string,en:string)=>string;
type Value=string|number|boolean|null;
type Cell={ref:string;value:Value;formula?:string};
type System='1900'|'1904';
type Area=NonNullable<ReturnType<typeof sheetRange>>;
type Grid={area:Area;rows:Cell[][];dateSystem:System};
export type Rule={range:string;op:string;value:string;result:string};
export type Operation='condition'|'stats'|'evaluate'|'join'|'interval'|'rank'|'lookup';
export type FormulaRequest={
  kind:Operation;range:string;target:string;mode?:string;option?:string;second?:string;
  separator?:string;rules?:Rule[];fallback?:string;columns?:number[];
};
export type FormulaPlan={commands:SingleEdit[];preview:string[][];warnings:string[];written:number;occupied:number};
const reference=(row:number,column:number)=>sheetColumn(column)+row;
const overlaps=(a:Area,b:Area)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;
const nonempty=(c:Cell)=>c.formula||c.value!==null&&c.value!=='';
const text=(v:Value)=>v==null?'':typeof v==='boolean'?String(v).toUpperCase():String(v);
const quoted=(v:string)=>'"'+v.replaceAll('"','""')+'"';
const literal=(v:string)=>/^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/iu.test(v)&&Number.isFinite(Number(v))?v:quoted(v);
const asCell=(c:Fields):Cell=>{
  const content=object(c.content);
  const value=content.kind==='blank'?null:
    content.kind==='number' && typeof content.value==='number' || content.kind==='boolean' && typeof content.value==='boolean'?content.value:
    stringValue(object(content.value).text??content.value??c.display);
  return {ref:reference(Number(c.row),Number(c.column)),value,formula:stringValue(c.formula)};
};

// This AST view limits each reply to 500 cells. Read it in strips so a request never silently truncates.
export async function readFormulaGrid(read:Read,sheet:string,range:string,t:Label,limit=50000):Promise<Grid> {
  const area=sheetRange(range);
  if(!area||area.sheet)throw new Error(t('请选择当前表内的一处数据区域','Select a contiguous range on this sheet'));
  const {start,end}=area,width=end.column-start.column+1,height=end.row-start.row+1;
  if(width*height>limit)throw new Error(t('请分次处理，每次最多 '+limit+' 格','Process at most '+limit.toLocaleString('en-US')+' cells at a time.'));
  const rows:Cell[][]=Array.from({length:height},()=>[]);
  let dateSystem:System='1900';
  const step=Math.max(1,Math.floor(500/width));
  for(let r=start.row;r<=end.row;r+=step)for(let c=start.column;c<=end.column;c+=500) {
    const bottom=Math.min(end.row,r+step-1),right=Math.min(end.column,c+499);
    const range=reference(r,c)+':'+reference(bottom,right);
    const data=object((await read({view:'foreign-clipboard',sheet,range})).content);
    dateSystem=data.dateSystem==='1904'?'1904':'1900';
    const cells=records(data.cells);
    if(cells.length!==(bottom-r+1)*(right-c+1))throw new Error(t('没有完整读取选区','Cannot read the entire selection'));
    for(const raw of cells){
      const cell=asCell(raw);
      if(raw.unavailable)throw new Error(cell.ref+t(' 的公式尚未计算',' has a pending formula'));
      itemAt(rows, Number(raw.row)-start.row).push(cell);
    }
  }
  return {area,rows,dateSystem};
}

function arithmetic(v:Value) {
  const expr=text(v).trim().replace(/^=/u,'').replaceAll('×','*').replaceAll('÷','/');
  try {
    visitXlsxFormula(parseXlsxFormula(expr),(node:{kind:string;operator?:string})=>{
      if(['number','group','percent'].includes(node.kind)||
        node.kind==='unary'&&['+','-'].includes(node.operator??'')||
        node.kind==='binary'&&['+','-','*','/','^'].includes(node.operator??''))return true;
      throw new Error('Non-arithmetic input');
    });
    return expr;
  }catch{return ''}
}

async function evaluate(read:Read,sheet:string,cell:string,expressions:string[]) {
  const result:Fields[]=[];
  for(let i=0;i<expressions.length;i+=255) {
    const args=expressions.slice(i,i+255);
    const page=await read({view:'formula-preview',sheet,cell,formula:'0',args});
    result.push(...records(page.args));
  }
  return result;
}

function dateValue(value:Value,system:System) {
  const serial=typeof value==='number'?value:parseSheetDateEntry(text(value),'year-month-day',system)?.value;
  if(serial===undefined)return;
  try {
    const date=xlsxSerialToDateTime(serial,system);
    if(date.kind==='calendar'||date.kind==='excel1900LeapDay')return {...date,serial};
  }catch{return}
  return undefined;
}
function dateDifference(a:Value,b:Value,system:System,unit:string|undefined,t:Label) {
  const start=dateValue(a,system),end=dateValue(b,system);
  if(!start||!end)return t('日期无效','Invalid date');
  if(end.serial<start.serial)return t('结束日期早于开始日期','End precedes start');
  const months=(end.year-start.year)*12+(end.month-start.month)-(end.day<start.day?1:0);
  if(unit==='years')return Math.floor(months/12);
  if(unit==='months')return months;
  const days=Math.floor(end.serial)-Math.floor(start.serial);
  return unit==='weeks'?Math.floor(days/7):days;
}

export async function lookupHeaders(read:Read,sheet:string,ranges:string[],t:Label) {
  return Promise.all(ranges.map(async range=>{
    const bounds=sheetRange(range);
    if(!bounds||bounds.sheet||bounds.start.column===bounds.end.column||bounds.start.row===bounds.end.row)
      throw new Error(t('请选择至少两行两列、包含标题的数据区域','Select at least two rows and two columns including headers'));
    const {row,column}=bounds.start;
    const headers=await readFormulaGrid(read,sheet,reference(row,column)+':'+reference(row,bounds.end.column),t);
    return itemAt(headers.rows, 0).map((cell,i)=>({column:sheetColumn(column+i),name:text(cell.value)}));
  }));
}

function lookup(source:Grid,target:Grid,request:FormulaRequest,sheet:string,t:Label):FormulaPlan {
  const [key,from,match,to]=request.columns??[];
  if(key==null||from==null||match==null||to==null||[key,from,match,to].some((n,i)=>n==null||!Number.isInteger(n)||n<0||n>=itemAt((i<2?source:target).rows, 0).length)
    ||key===from||match===to||overlaps(source.area,target.area))
    throw new Error(t('请选择不重叠的两表，并为键和内容选择不同列','Use separate tables and distinct key and value columns'));
  const commands:SingleEdit[]=[],warnings:string[]=[],preview:string[][]=[];
  const values=new Map<string,Cell>(),repeated=new Set<string>();
  const id=(v:Value)=>text(v).trim().toLowerCase();
  for(const row of source.rows.slice(1)){
    const label=id(itemAt(row, key).value);
    if(!label)continue;
    if(values.has(label))repeated.add(label);
    else values.set(label,itemAt(row, from));
  }
  if(repeated.size){
    const labels=source.rows.slice(1).map(row=>text(itemAt(row, key).value)).filter(name=>repeated.has(id(name)));
    warnings.push(t('重复键，已跳过 ','Duplicate keys skipped ')+[...new Set(labels)].join('、'));
  }
  for(const row of target.rows.slice(1)){
    const k=itemAt(row, match),dest=itemAt(row, to),label=id(k.value),item=values.get(label);
    if(!label||repeated.has(label))continue;
    if(!item){warnings.push(k.ref+t(' 未匹配 ',' unmatched ')+text(k.value));continue}
    if(nonempty(dest)&&request.mode!=='replace')continue;
    commands.push({kind:'sheet.setCell',sheet,cell:dest.ref,value:item.value});
    preview.push([dest.ref,text(k.value),text(item.value)]);
  }
  return {commands,warnings,preview,written:commands.length,occupied:0};
}

export async function planFormulaTool(read:Read,sheet:string,request:FormulaRequest,t:Label):Promise<FormulaPlan> {
  const {kind,range,mode,option}=request;
  if(!['condition','stats','evaluate','join','interval','rank','lookup'].includes(kind))
    throw new Error(t('不支持的便捷公式操作','Unsupported formula helper operation'));
  const cache=new Map<string,Grid>();
  async function source(range:string) {
    const data=cache.get(range)??await readFormulaGrid(read,sheet,range,t);
    cache.set(range,data);
    return data;
  }
  const primary=await source(range),{rows,area,dateSystem}=primary;
  if(kind==='lookup')return lookup(primary,await source(request.second??''),request,sheet,t);
  if(kind!=='join'&&area.start.column!==area.end.column)throw new Error(t('请选择一列数据','Select one column'));
  const inserted=mode==='insert',overwrite=mode==='overwrite'&&kind==='evaluate';
  const output=inserted?{column:area.end.column+1,row:area.start.row}:overwrite?area.start:sheetAddress(request.target);
  if(!output)throw new Error(t('请选择一个输出首格','Select one output cell'));
  const startCell=reference(output.row,output.column);
  const commands:SingleEdit[]=[],preview:string[][]=[],warnings:string[]=[];
  let values:Value[][]=[],formulas:string[]=[];
  if(kind==='condition'||kind==='stats'){
    const rules=request.rules??[];
    if(!rules.length)throw new Error(t('请添加条件','Add a condition'));
    const conditions:Grid[]=[];
    for(const rule of rules){
      if(!['=','<>','>','<','>=','<='].includes(rule.op))throw new Error(t('比较符无效','Invalid comparison'));
      const data=await source(rule.range);
      if(data.rows.length!==rows.length||itemAt(data.rows, 0).length!==1)throw new Error(t('条件列与计算区域行数必须一致','Select columns of equal length'));
      conditions.push(data);
    }
    if(kind==='condition'){
      formulas=rows.map((_,i)=>rules.reduceRight((rest,rule,j)=>
        'IF('+itemAt(itemAt(itemAt(conditions, j).rows, i), 0).ref+rule.op+literal(rule.value)+','+literal(rule.result)+','+rest+')',literal(request.fallback??'')));
    }else{
      const operands=rules.flatMap((rule,j)=>{
        const data=itemAt(conditions, j).rows;
        return [itemAt(itemAt(data, 0), 0).ref+':'+itemAt(itemAt(data,data.length-1), 0).ref,quoted(rule.op+rule.value)];
      });
      if(option!=='count')operands.unshift(itemAt(itemAt(rows, 0), 0).ref+':'+itemAt(itemAt(rows,rows.length-1), 0).ref);
      formulas=[(option==='count'?'COUNTIFS':option==='average'?'AVERAGEIFS':'SUMIFS')+'('+operands.join(',')+')'];
    }
    const results=await evaluate(read,sheet,startCell,formulas.slice(0,8));
    for(const [i,f] of formulas.entries()){
      const cell=reference(output.row+i,output.column);
      commands.push({kind:'sheet.setCell',sheet,cell,value:null,formula:{kind:'normal',text:f}});
      if(i<8){
        const result=results[i];
        if(!result||result.invalid||result.pending)throw new Error(t('公式无法计算，请检查条件','Check the formula conditions'));
        preview.push([cell,'='+f,stringValue(result.value)]);
      }
    }
  }else if(kind==='evaluate'){
    const expr=rows.map(row=>arithmetic(itemAt(row,0).value));
    const results=await evaluate(read,sheet,startCell,expr);
    values=rows.map((row,i)=>{
      const c=itemAt(row,0);
      const result=results[i];
      if(expr[i]&&result&&!result.error&&result.value!==undefined&&Number.isFinite(Number(result.value)))return [Number(result.value)];
      const reason=stringValue(result?.error)||t('无效算式','Invalid expression');
      warnings.push(c.ref+' '+reason);
      return [reason];
    });
  }else if(kind==='join'){
    const groups=option==='all'?[rows.flat()]:option==='column'?itemAt(rows, 0).map((_,i)=>rows.map(r=>itemAt(r, i))):rows;
    values=groups.map(group=>[group.map(c=>text(c.value)).join(request.separator??'')]);
  }else if(kind==='interval'){
    const other=await source(request.second??'');
    if(other.rows.length!==rows.length||itemAt(other.rows, 0).length!==1)throw new Error(t('请选择等长的两列日期','Select date columns of equal length'));
    values=rows.map((row,i)=>{
      const c=itemAt(row,0);
      const result=dateDifference(c.value,itemAt(itemAt(other.rows, i), 0).value,dateSystem,option,t);
      if(typeof result==='string')warnings.push(c.ref+' / '+itemAt(itemAt(other.rows, i), 0).ref+' '+result);
      return [result];
    });
  }else if(kind==='rank'){
    const numbers=rows.map(row=>itemAt(row,0).value).filter((v):v is number=>typeof v==='number');
    numbers.sort((a,b)=>option==='asc'?a-b:b-a);
    const ranks=new Map<number,number>();
    numbers.forEach((n,i)=>{if(!ranks.has(n))ranks.set(n,mode==='dense'?ranks.size+1:i+1)});
    values=rows.map((row)=>{
      const c=itemAt(row,0);
      if(typeof c.value==='number')return [ranks.get(c.value)??null];
      warnings.push(c.ref+t(' 不是数字',' is not numeric'));return [null];
    });
  }

  const width=values[0]?.length??1,height=formulas.length||values.length;
  const end={row:output.row+height-1,column:output.column+width-1};
  if(end.column>sheetLimits.columns||end.row>sheetLimits.rows)throw new Error(t('输出超出工作表边界','Output exceeds sheet limits'));
  const outputArea={start:output,end,sheet:undefined};
  if(!overwrite&&!inserted&&[...cache.values()].some(g=>overlaps(g.area,outputArea)))
    throw new Error(t('输出将覆盖源数据，请重新选择','The output overlaps source data'));
  if(inserted)commands.push({kind:'sheet.insertColumns',sheetId:sheet,beforeColumn:output.column,count:width});
  if(values.length){
    commands.push({kind:'sheet.setRange',sheet,startCell,values});
    values.slice(0,8).forEach((line,i)=>preview.push([reference(output.row+i,output.column),...line.map(text)]));
  }
  if(commands.length>1000)throw new Error(t('单次操作最多可写入 1000 条公式','Write up to 1,000 formulas at a time'));
  const occupied=inserted||overwrite?0:(await readFormulaGrid(read,sheet,startCell+':'+reference(end.row,end.column),t)).rows.flat().filter(nonempty).length;
  return {commands,preview,warnings,written:width*height,occupied};
}
