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
import { sheetAddress, sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { cellAt } from './gridIndex.js';

type Position = { row:number; column:number };
type Region = { reference?:string; range?:string };
type Worksheet = {
  cells:readonly Position[];
  rows:readonly unknown[];
  columnRanges:readonly unknown[];
  opaqueSource?:boolean;
  protection?:{sheet?:boolean};
  autoFilter?:unknown;
  hyperlinks?:readonly Region[];
  mergedRanges?:readonly Region[];
  tables?:readonly Region[];
  comments?:readonly Region[];
  reviewConversations?:readonly Region[];
  drawings?:readonly object[];dataValidations?:readonly object[];conditionalFormattingRules?:readonly object[];
  sparklineGroups?:readonly object[];extensions?:readonly object[];protectedRanges?:readonly object[];
  customViews?:readonly object[];customProperties?:readonly object[];cellWatches?:readonly object[];smartTags?:readonly object[];webPublishItems?:readonly object[];
};
type Workbook = {
  source:{relationships:readonly {source:string}[]};
  workbook:{
    sheets:readonly {id:string; name:string; kind:string; state:string; partPath:string}[];
    security?:{protection?:{lockStructure?:boolean}};
    definedNames:readonly {scope:{kind:string;sheetId?:string}}[];
  };
  worksheets:ReadonlyMap<string,Worksheet>;
};

function occupied(sheet:Worksheet,start:Position,count:number) {
  const {column,row}=start;
  const end=row+count-1;
  const ref=(index:number)=>sheetColumn(column)+index;
  for(let i=row;i<=end;i++)if(cellAt(sheet.cells,{row:i,column}))return ref(i);
  for(const items of [sheet.mergedRanges,sheet.hyperlinks,sheet.tables,sheet.comments,sheet.reviewConversations]){
    for(const item of items??[]){
      const bounds=sheetRange(item.reference??item.range??'');
      if(bounds&&column>=bounds.start.column&&column<=bounds.end.column&&row<=bounds.end.row&&end>=bounds.start.row)
        return ref(Math.max(row,bounds.start.row));
    }
  }
  return undefined;
}

// A visually empty grid can still contain e.g. an object, an empty-string formula,
// a note, a protected range, or an unsupported relationship. Never delete those.
const preserved = ['mergedRanges','hyperlinks','comments','reviewConversations',
  'tables','drawings','dataValidations','conditionalFormattingRules','sparklineGroups','extensions',
  'protectedRanges','customViews','customProperties','cellWatches','smartTags','webPublishItems'] as const;
export function worksheetOrganization(ast:Workbook,request:{destination?:string;start?:string;back?:string}){
  const {sheets,definedNames,security}=ast.workbook;
  const owners=new Set(ast.source.relationships.map(r=>r.source));
  const scoped=new Set(definedNames.map(n=>n.scope.sheetId));
  const start=sheetAddress(request.start??'A1'),back=sheetAddress(request.back??'A1');
  const count=sheets.filter(s=>s.kind==='worksheet'&&s.state==='visible').length;
  return {
    locked:!!security?.protection?.lockStructure,
    sheets:sheets.map(({id,name,kind,state,partPath})=>{
      const sheet=ast.worksheets.get(id);
      const visible=kind==='worksheet'&&state==='visible';
      if(!sheet||sheet.opaqueSource||kind!=='worksheet')return {id,name,visible,unavailable:true};
      const protectedSheet=!!sheet.protection?.sheet;
      const blank=visible&&!sheet.cells.length&&!sheet.rows.length&&!sheet.columnRanges.length&&!protectedSheet&&!sheet.autoFilter&&!owners.has(partPath)&&!scoped.has(id)
        &&!preserved.some(key=>isList(sheet[key])&&sheet[key].length);
      return {id,name,visible,blank,protectedSheet,
        ...(visible&&back&&{backConflict:occupied(sheet,back,1)}),
        ...(id===request.destination&&start&&{outputConflict:occupied(sheet,start,count)})};
    }),
  };
}
