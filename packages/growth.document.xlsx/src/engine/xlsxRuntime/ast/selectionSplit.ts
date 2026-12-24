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
import { object } from '@mokrew/contracts/field-values';
import { availableWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange, type SheetLayout, type SheetMerge } from '@mokrew/document/sheet-layout';

import { planForeignClipboardPaste, type readForeignClipboardSource } from './foreignClipboard.js';

type Sheet = { sheetId?: number; id: string; name: string; layout?:SheetLayout; merges?:readonly SheetMerge[] };
type Row = { cells: readonly { column: number; value?: unknown; occupied?: boolean; conditionalFormatting?: {style?: DocumentFields} }[] };
type Run = { first: number; last: number };
type Group = { name: string; rows: number; ranges: Run[] };

export function planXlsxWorksheetSplit(sheets: readonly Sheet[], sheet: Sheet,
  rows: ReadonlyMap<number,Row>, request: DocumentFields,
  transfer?: (ref:string)=>ReturnType<typeof readForeignClipboardSource>) {
  const range = typeof request.range==='string' ? sheetRange(request.range) : undefined;
  const column = Number(request.keyColumn);
  const header = request.header !== false;
  if (!range || range.sheet || !Number.isSafeInteger(column) || column<1
    || range.start.column+column-1>range.end.column || range.end.row-range.start.row<(header?2:1)) {
    throw new Error('请选择包含至少两行数据的范围，并指定分组列。');
  }
  const width = range.end.column-range.start.column+1;
  if ((range.end.row-range.start.row+1)*width>1_000) throw new RangeError('分拆范围最多包含 1000 个单元格。');
  const first = range.start.row + (header?1:0);
  const groupBy = range.start.column+column-1;
  const files=request.files===true;
  const names = new Set((files?[]:sheets).map(row=>row.name.toLocaleLowerCase('und')));
  names.add('history');
  const prefix = typeof request.prefix==='string' ? request.prefix.trim() : '';
  const groups = new Map<string,Group>();
  for (let row=first; row<=range.end.row; row++) {
    const cells = rows.get(row)?.cells ?? [];
    if (!cells.some(cell=>cell.column>=range.start.column && cell.column<=range.end.column
      && (cell.occupied || cell.value!==undefined && cell.value!==''))) continue;
    const key = String(cells.find(cell=>cell.column===groupBy)?.value ?? '').trim();
    let group = groups.get(key);
    if (!group) {
      const caption = (prefix ? prefix+' '+key : key).replace(/[\\/?:*\[\]\u0000-\u001f]+/gu,' ')
        .trim().replace(/^'+|'+$/gu,'');
      const base = Array.from(caption || 'Blank').slice(0,31).join('').trimEnd().replace(/'+$/u,'');
      const name = availableWorksheetName(base, names);
      names.add(name.toLocaleLowerCase('und'));
      group = {name,rows:0,ranges:[]};
      groups.set(key,group);
    }
    const run = group.ranges.at(-1);
    if (run?.last===row-1) run.last = row;
    else group.ranges.push({first:row,last:row});
    group.rows++;
  }
  if (groups.size<2) return { groups:[],commands:[] };
  if (groups.size>50) throw new RangeError('一次分拆最多创建 50 张工作表。');
  const issued=Number(String(request.nextSheetId??'').split(':').at(-1));
  let id = Math.max(0,...sheets.map(item=>item.sheetId ?? 0),Number.isSafeInteger(issued)?issued-1:0);
  const commands: DocumentFields[] = [];
  const outputs:{name:string;commands:DocumentFields[]}[]=[];
  const samples:string[][][]=[];
  const layout=sheet.layout;
  // A merged title immediately above the field names can be separated by one blank spacer.
  const title=header&&request.includeTitle!==false&&sheet.merges?.find(merge=>
    merge.startColumn===range.start.column && merge.endColumn===range.end.column && merge.startRow===merge.endRow &&
    (merge.endRow===range.start.row-1 || merge.endRow===range.start.row-2 &&
      !rows.get(merge.endRow+1)?.cells.some(c=>c.column>=range.start.column&&c.column<=range.end.column&&c.occupied)));
  const firstHeading=title?title.startRow:range.start.row;
  const value=(row:number,col:number)=>String(rows.get(row)?.cells.find(c=>c.column===col)?.value??'');
  const anchor={first:firstHeading,last:range.start.row};
  const rowHeights=new Map(layout?.rows?.map(row=>[row.row,row.height]));
  const widths=Array.from({length:width},(_,index)=>{
    const column=range.start.column+index;
    return layout?.columns?.find(span=>span.min<=column&&column<=span.max)?.width??layout?.defaultColumnWidth;
  });
  for (const group of groups.values()) {
    if (!files&&id>=0xFFFF_FFFF) throw new RangeError('工作簿没有可用的工作表编号。');
    const target = files?'workbook:sheet:1':'workbook:sheet:'+(++id);
    const edits:DocumentFields[]=files?[]:commands;
    if(!files)edits.push({kind:'workbook.addSheet',name:group.name});
    else if(group.name!=='Sheet1')edits.push({kind:'workbook.renameSheet',sheetId:target,name:group.name});
    for(let index=0;index<width;){
      const span=widths[index];
      let end=index+1;
      while(end<width&&widths[end]===span)end++;
      if(span!==undefined&&span>0)edits.push({kind:'sheet.setColumnProperties',sheetId:target,min:index+1,max:end,width:span});
      index=end;
    }
    let destination=1;
    const sample:string[][]=[];
    const runs=header?[anchor,...group.ranges]:group.ranges;
    for(const run of runs){
      const ref=(first:number,last:number)=>sheetColumn(range.start.column)+first+':'+sheetColumn(range.end.column)+last;
      if(!files)edits.push({kind:'sheet.copyRange',sourceSheetId:sheet.id,destinationSheetId:target,
        range:ref(run.first,run.last),destinationCell:'A'+destination});
      else{
        const step=Math.floor(500/width);
        if(!step)throw new RangeError('分组文件超过单次可复制的列数。');
        for(let offset=run.first;offset<=run.last;offset+=step){
          const copy=transfer?.(ref(offset,Math.min(offset+step-1,run.last)));
          if(!copy)throw new Error('无法读取分组数据。');
          // A detached file must never resolve formulas against a different workbook.
          // Keep evaluated values and the current conditional colours in its native cell styles.
          for(const cell of copy.cells){
            delete cell.formula;
            const paint=rows.get(cell.row)?.cells.find(c=>c.column===cell.column)?.conditionalFormatting?.style;
            if(!paint)continue;
            const color=(value:unknown)=>typeof value==='string'&&/^#[0-9a-f]{6}$/iu.test(value)?
              {kind:'rgb',rgb:'FF'+value.slice(1).toUpperCase()}:undefined;
            const fill=color(paint.backgroundColor),ink=color(paint.color);
            if(fill)cell.style.fill={pattern:'solid',foreground:fill};
            cell.style.font={...object(cell.style.font),...(ink&&{color:ink}),...(paint.fontWeight!==undefined?{bold:Number(paint.fontWeight)>=600}:{})};
          }
          edits.push(...planForeignClipboardPaste('1900',{mode:'all',source:copy,sheet:target,cell:'A'+(destination+offset-run.first)}).commands);
        }
        for(const merge of sheet.merges??[]){
          if(merge.startRow<run.first||merge.endRow>run.last||merge.startColumn<range.start.column||merge.endColumn>range.end.column)continue;
          const address=(row:number,column:number)=>sheetColumn(column-range.start.column+1)+(row-run.first+destination);
          edits.push({kind:'sheet.mergeCells',sheetId:target,
            range:address(merge.startRow,merge.startColumn)+':'+address(merge.endRow,merge.endColumn)});
        }
      }
      for(let row=run.first;row<=run.last;row++){
        const height=rowHeights.get(row)??layout?.defaultRowHeight;
        if(height!==undefined&&height>0&&height!==15)
          edits.push({kind:'sheet.setRowProperties',sheetId:target,row:destination+row-run.first,height});
        if(run!==anchor&&sample.length<3){
          const start=Math.max(range.start.column,groupBy-1);
          sample.push(Array.from({length:Math.min(4,range.end.column-start+1)},(_,i)=>value(row,start+i)));
        }
      }
      destination+=run.last-run.first+1;
    }
    samples.push(sample);
    if(files)outputs.push({name:group.name,commands:edits});
  }
  if (commands.length>1_000) throw new RangeError('请缩小分拆范围。');
  return {groups:[...groups.values()].map(({name,rows})=>({name,rows})),commands,samples,
    ...(title?{titleRange:title.reference}:{}),...(files?{outputs}:{})};
}
