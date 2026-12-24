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
import { isList } from '../spreadsheet/array.js';
import {parseXlsxCellRangeReference} from '../spreadsheet/cellReference.js';
import type {XlsxRowPages} from '../ast/rowPages.js';
type SortKey = {column:number;order:'ascending'|'descending';sortBy?:string;customList?:string;
  color?:string;iconSet?:string;iconId?:number;differentialFormatId?:number};
type Sort = {range:string;keys:readonly SortKey[];hasHeader?:boolean;tableId?:string};

export function sortPagedRecords(pages:XlsxRowPages,edit:Sort,signal?:AbortSignal){
  const {start,end}=parseXlsxCellRangeReference(edit.range);
  const width=end.column-start.column+1;
  const first=start.row+Number(edit.hasHeader===true);
  if(edit.tableId || start.column!==pages.first || end.column!==pages.last ||
      first>end.row || width*(end.row-first+1)>1_000_000 || pages.filter)
    throw new Error('Paged sort requires complete unfiltered rows');
  if(!isList(edit.keys) || !edit.keys.length || edit.keys.length>64 ||
    edit.keys.some(k=>!Number.isSafeInteger(k.column)||k.column<1||k.column>width||
      !['ascending','descending'].includes(k.order)) || new Set(edit.keys.map(k=>k.column)).size!==edit.keys.length)
    throw new TypeError('Invalid XLSX sort key');
  const records: { row: number; values: number[]; }[]=[];
  for(let row=first;row<=end.row;row++){
    if((row&255)===0) signal?.throwIfAborted();
    const cells=pages.read(row);
    if(cells.length!==width) throw new Error('Paged sort requires dense rows');
    const values=edit.keys.map(key=>{
      const cell=itemAt(cells, key.column-1);
      if(cell.formula || cell.content?.kind!=='number') throw new Error('Paged sort requires numeric input keys');
      return cell.content.value;
    });
    records.push({row,values});
  }
  records.sort((a,b)=>{
    for(let i=0;i<edit.keys.length;i++){
      const delta=itemAt(a.values, i)-itemAt(b.values, i);
      if(delta) return itemAt(edit.keys, i).order==='descending' ? -delta : delta;
    }
    return a.row-b.row;
  });
  signal?.throwIfAborted();
  return pages.permute(first,records.map(r=>r.row));
}

type Filter={reference:string;columnId:number;criteria?:null|import('../spreadsheet/spreadsheetTypes.js').XlsxFilterCriteria};
export function filterPagedRecords(pages:XlsxRowPages,edit:Filter,signal?:AbortSignal){
  const {start,end}=parseXlsxCellRangeReference(edit.reference);
  const {criteria,columnId,reference}=edit;
  if(pages.filter && (pages.filter.reference!==reference || pages.filter.columnId!==columnId))
    throw new Error('Clear the existing paged filter first');
  if(!criteria) return pages.filter?pages.withFilter(undefined,new Set<number>()):pages;
  if(criteria.kind!=='values' || criteria.blank || criteria.dateGroups?.length || !criteria.values.length ||
     criteria.values.length>10000 || criteria.values.some(x=>typeof x!=='string'||!/^[-]?\d+(?:\.\d+)?$/u.test(x)||String(Number(x))!==x))
    throw new Error('Paged filters require plain numeric values');
  const values=Object.freeze(criteria.values.filter(value=>typeof value==='string'));
  const matches=new Set(values);
  const hidden=new Set<number>();
  for(let row=start.row+1;row<=end.row;row++){
    if((row&255)===0) signal?.throwIfAborted();
    const cell=pages.read(row).find(c=>c.column===start.column+columnId);
    if(!cell||cell.content?.kind!=='number') throw new Error('Paged filters require numeric data');
    if(!matches.has(String(cell.content.value))) hidden.add(row);
  }
  return pages.withFilter(Object.freeze({reference,columnId,values}),hidden);
}
