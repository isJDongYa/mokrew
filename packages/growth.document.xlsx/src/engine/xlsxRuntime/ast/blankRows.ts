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
import { sheetRange } from '@mokrew/document/sheet-layout';

type Span = {startRow:number;count:number};
type Region = {reference?:string;range?:string};
type Sheet = {
  opaqueSource?:boolean; protection?:{sheet?:boolean};
  rows:readonly {index:number;hidden?:boolean}[];
  cells:readonly {row:number;content?:{kind?:string};formula?:unknown;cellMetadataIndex?:number;valueMetadataIndex?:number}[];
  mergedRanges?:readonly Region[]; tables?:readonly Region[]; hyperlinks?:readonly Region[];
  comments?:readonly Region[];reviewConversations?:readonly Region[];
  drawings?:readonly {anchor?:{kind?:string;from?:{row:number};to?:{row:number}}}[];
};

// Blankness is a property of the whole row. A formula with no cached result,
// a hidden row, or a note outside the selected columns must survive cleanup.
export function blankRowPlan(sheet:Sheet|undefined,range:string) {
  const area=sheetRange(range);
  if(!sheet||sheet.opaqueSource||sheet.protection?.sheet||!area)throw new Error('请选择可编辑的工作表区域');
  const first=area.start.row,last=area.end.row;
  const occupied=new Uint8Array(last-first+1);
  const keep=(from:number,to=from)=>{
    if(to>=first&&from<=last)occupied.fill(1,Math.max(0,from-first),Math.min(occupied.length,to-first+1));
  };
  for(const row of sheet.rows)if(row.hidden)keep(row.index);
  let used=0;
  for(const cell of sheet.cells){
    used=Math.max(used,cell.row);
    if(cell.formula||cell.content?.kind!=='blank'||cell.cellMetadataIndex!=null||cell.valueMetadataIndex!=null)keep(cell.row);
  }
  for(const objects of [sheet.mergedRanges,sheet.tables,sheet.hyperlinks,sheet.comments,sheet.reviewConversations]){
    for(const item of objects??[]){
      const bounds=sheetRange(item.reference??item.range??'');
      if(bounds)keep(bounds.start.row,bounds.end.row);
    }
  }
  for(const drawing of sheet.drawings??[]){
    const {from,to}=drawing.anchor??{};
    if(from)keep(from.row,to?.row??from.row);
  }
  const spans:Span[]=[];
  // Larger row numbers are removed first, so all coordinates are from the original revision.
  for(let row=Math.min(used,last);row>=first;){
    if(occupied[row-first]){row--;continue}
    const end=row;
    do { row--; }while(row>=first&&!occupied[row-first]);
    spans.push({startRow:row+1,count:end-row});
  }
  return spans;
}
