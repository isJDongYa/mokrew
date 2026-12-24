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
import {sheetColumn,sheetLimits,sheetRange} from '@mokrew/document/sheet-layout';
import { itemAt, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import {readFormulaGrid} from './sheet-formula-plan.js';

type Read=(request:Fields)=>Promise<Fields>;
type Label=(zh:string,en:string)=>string;
type Data=Awaited<ReturnType<typeof readFormulaGrid>>;
type Value=Data['rows'][number][number]['value'];
export type LookupTable=Data&{sheet:string};
export type Pair={from:number;to:number};
export type Mode='replace'|'insert'|'blanks';
const text=(value:Value)=>value==null?'':String(value);
const key=(value:Value)=>text(value).trim().toLowerCase();
export const fieldTitle=(table:LookupTable,index:number)=>{
  const label=text(itemAt(itemAt(table.rows, 0), index).value).trim();
  return label||sheetColumn(table.area.start.column+index);
};

export async function lookupTables(read:Read,source:string,target:string,active:string,t:Label){
  const book=await read({view:'sheet-organization'});
  // Preserve the original data panel's 64 fields and 1,000 records per range.
  // Validate before loading the AST strips and creating the column selectors.
  const width=64,recordsPerTable=1000;
  const get=(reference:string)=>{
    const area=sheetRange(reference);
    if(!area)throw new Error(t('请选择一处数据区域','Select a data range.'));
    const sheet=records(book.sheets).find(s=>area.sheet?stringValue(s.name).toLowerCase()===area.sheet.toLowerCase():s.id===active);
    if(!sheet)throw new Error(t('找不到所选的工作表','Worksheet not found.'));
    const {start,end}=area;
    if(start.row===end.row||start.column===end.column)
      throw new Error(t('请选取包含标题的至少两行两列','Select at least two rows and two columns including the headers.'));
    if(end.column-start.column>=width||end.row-start.row>recordsPerTable)
      throw new Error(t('每个区域最多支持 64 列、1000 条记录','Select up to 64 columns and 1,000 records in each table.'));
    return {sheet,area,range:sheetColumn(start.column)+start.row+':'+sheetColumn(end.column)+end.row};
  };
  const a=get(source),b=get(target);
  if(b.sheet.protectedSheet)throw new Error(t('录入表受保护','Destination is protected.'));
  if(a.sheet.id===b.sheet.id&&a.area.start.row<=b.area.end.row&&a.area.end.row>=b.area.start.row&&
    a.area.start.column<=b.area.end.column&&a.area.end.column>=b.area.start.column)
    throw new Error(t('查找表区域与录入表区域不能重叠','Select two non-overlapping ranges.'));
  const load=async({range,sheet}:ReturnType<typeof get>)=>{
    const id=stringValue(sheet.id);
    return {...await readFormulaGrid(read,id,range,t,width*(recordsPerTable+1)),sheet:id};
  };
  const left=await load(a),right=await load(b);
  await read({view:'sheet-organization',expected:book.expected});
  return {left,right,expected:book.expected};
}

export function defaultFields(left:LookupTable,right:LookupTable) {
  const matches:Pair[]=[];
  const names=new Map<string,number>();
  itemAt(right.rows, 0).forEach((c,i)=>{const name=key(c.value);if(name&&!names.has(name))names.set(name,i)});
  itemAt(left.rows, 0).forEach((c,from)=>{
    const name=key(c.value),to=names.get(name);
    if(to!==undefined){matches.push({from,to});names.delete(name)}
  });
  // The editor assigns common leading headings to the compound key and the final one to the output.
  if(matches.length>1){
    const last=matches.pop();
    if(last!==undefined)return {outputs:[last],keys:matches};
  }
  const first=matches[0]??{from:0,to:0};
  const last=(table:LookupTable,k:number)=>itemAt(table.rows, 0).length-1===k?k-1:itemAt(table.rows, 0).length-1;
  return {keys:[first],outputs:[{from:last(left,first.from),to:last(right,first.to)}]};
}

export function planEntry(left:LookupTable,right:LookupTable,keys:Pair[],outputs:Pair[],mode:Mode,choices:Map<number,number>,t:Label){
  if(!keys.length||!outputs.length)throw new Error(t('请分别添加查找字段和录入字段','Add both a key and an output field.'));
  const fields=[...keys,...outputs];
  for(const side of ['from','to'] as const){
    const table=side==='from'?left:right;
    if(fields.some(pair=>!itemAt(table.rows, 0)[pair[side]]))throw new Error(t('请选择字段','Choose columns.'));
    if(new Set(fields.map(pair=>pair[side])).size!==fields.length)
      throw new Error(t('请为查找和录入选择不同字段','Choose distinct key and output columns.'));
  }
  // Encode a tuple instead of joining with a delimiter that might occur in a key.
  const id=(line:Data['rows'][number],side:'from'|'to')=>{
    const values=keys.map(pair=>key(itemAt(line, pair[side]).value));
    return values.every(Boolean)?JSON.stringify(values):'';
  };
  const index=new Map<string,number[]>();
  left.rows.forEach((line,i)=>{
    if(!i)return;
    const k=id(line,'from');
    if(!k)return;
    const group=index.get(k);
    if(group)group.push(i);else index.set(k,[i]);
  });
  const insert=mode==='insert',sheet=right.sheet;
  const {start,end}=right.area;
  const commands:SingleEdit[]=[];
  const columns=outputs.map(({to})=>start.column+to);
  const positions=columns.map(col=>insert?col+columns.filter(k=>k<col).length:col);
  if(insert){
    if(end.column+columns.length>sheetLimits.columns)throw new Error(t('插入列超出工作表边界','Inserted columns exceed the sheet.'));
    for(const beforeColumn of [...columns].sort((a,b)=>b-a))
      commands.push({kind:'sheet.insertColumns',sheetId:sheet,beforeColumn,count:1});
  }
  // Preserve unmatched rows and formulas. Only consecutive matches in a column
  // can be coalesced into one range without rewriting untouched cells.
  const runs=new Map<number,{last:number;values:Value[][]}>();
  const put=(column:number,row:number,value:Value)=>{
    const run=runs.get(column);
    if(run&&run.last+1===row){run.values.push([value]);run.last=row;return}
    const values=[[value]];
    runs.set(column,{last:row,values});
    commands.push({kind:'sheet.setRange',sheet,startCell:sheetColumn(column)+row,values});
  };
  // In the insert mode the original header moves right. The new column has no header.
  let matched=0,written=0,occupied=0,duplicates=0,unmatched=0;
  const rows=right.rows.slice(1).map((line,i)=>{
    const row=start.row+1+i;
    const candidates=index.get(id(line,'to'))??[];
    if(candidates.length>1)duplicates++;
    if(!candidates.length)unmatched++;
    const selected=choices.get(row)??candidates[0];
    const chosen=selected&&candidates.includes(selected)?left.rows[selected]:undefined;
    const values:string[]=[];
    if(chosen){
      matched++;
      outputs.forEach(({from,to},j)=>{
        const dest=itemAt(line, to),src=itemAt(chosen, from);
        const used=dest.formula||dest.value!==null&&dest.value!=='';
        if(used&&!insert){
          occupied++;
          if(mode==='blanks')return;
        }
        put(itemAt(positions, j),row,src.value);
        values.push(sheetColumn(itemAt(positions, j))+row+' ← '+text(src.value));
        written++;
      });
    }
    return {row,candidates,selected,values,label:keys.map(pair=>text(itemAt(line, pair.to).value)).join(' / ')};
  });
  if(commands.length>1000)throw new Error(t('不连续的录入区域过多，请分批录入','Too many discontinuous entries. Split the selection.'));
  return {commands:written?commands:[],matched,written,unmatched,occupied,duplicates,rows};
}
