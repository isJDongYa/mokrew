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
import { itemAt, isObject } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import { worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';

type Sheet={id:string;name:string;sheetId?:number};
type Cell={row:number;column:number;textKind?:string;rawValue?:unknown;value?:unknown;formula?:string};
type Projected={outline:{kind?:string};byIndex:ReadonlyMap<number,{cells:Cell[]}>};

export function planWorksheetRecords(sheets:readonly Sheet[], views:ReadonlyMap<string,Projected>, request:DocumentFields) {
  const compare=request.view==='selection-compare';
  if (!isList(request.sources) || !request.sources.every(isObject) || request.sources.length<2 || request.sources.length>(compare?2:100))
    throw new RangeError('请至少选择两处数据来源。');
  const sources=request.sources.map((entry:DocumentFields)=>{
    const view=views.get(String(entry.sheet));
    const range=sheetRange(String(entry.range).toUpperCase());
    if (!view || view.outline.kind!=='worksheet' || !range || range.sheet)throw new RangeError('请检查来源工作表和范围。');
    const {start,end}=range;
    const height=end.row-start.row+1,width=end.column-start.column+1;
    const address=(row:number,column:number)=>sheetColumn(start.column+column)+(start.row+row);
    const cells=(row:number)=>{
      const result=new Map<number,Cell>();
      if(row<height)for(const cell of view.byIndex.get(start.row+row)?.cells??[])
        if(cell.column>=start.column&&cell.column<=end.column)result.set(cell.column-start.column,cell);
      return result;
    };
    return {sheet:String(entry.sheet),height,width,address,cells};
  });
  const first=itemAt(sources, 0),second=itemAt(sources, 1);
  if (compare) {
    const differences:DocumentFields[]=[];
    const rows=Math.max(first.height,second.height),cols=Math.max(first.width,second.width);
    if(rows*cols>1_000_000)throw new RangeError('请选取小于一百万格的比较区域。');
    const comparable=(cell?:Cell)=>cell?.textKind==='number'?Number(cell.rawValue):cell?.value;
    for(let row=0;row<rows;row++){
      const a=first.cells(row),b=second.cells(row);
      for(const col of new Set([...a.keys(),...b.keys()])){
        const left=a.get(col),right=b.get(col);
        if(Object.is(comparable(left),comparable(right))&&left?.textKind===right?.textKind&&left?.formula===right?.formula)continue;
        differences.push({left:left?.value,right:right?.value,leftFormula:left?.formula,rightFormula:right?.formula,
          a:row<first.height&&col<first.width?first.address(row,col):undefined,b:row<second.height&&col<second.width?second.address(row,col):undefined,
          kind:!left?'right':!right?'left':'different'});
        if(differences.length>10000)throw new RangeError('超过一万处差异，请分区比较。');
      }
    }
    return {differences,rows,cols};
  }
  const name=String(request.name??'').trim();
  if(worksheetNameIssue(name) || sheets.some(item=>item.name.toLowerCase()===name.toLowerCase()))
    throw new RangeError('请为追加结果输入有效且唯一的工作表名。');
  const target='workbook:sheet:'+(Math.max(0,...sheets.map(sheet=>sheet.sheetId??0))+1);
  const commands:DocumentFields[]=[{kind:'workbook.addSheet',name}];
  const headers=sources.map(source=>{
    const row=source.cells(0);
    const titles=Array.from({length:source.width},(_,col)=>String(row.get(col)?.value??'').trim());
    if(titles.some(value=>!value)||new Set(titles).size!==titles.length)throw new RangeError('每列需要一个非空且唯一的标题。');
    return titles;
  });
  const expected=itemAt(headers, 0);
  let destination=1;
  for (const [index,source] of sources.entries()){
    const titles=itemAt(headers, index);
    if (source.width!==first.width || expected.some((title,i)=>title!==titles[i]))
      throw new RangeError('来源 '+(index+1)+' 的标题顺序或列数不匹配。预期 '+expected.join(' | ')+'，实际 '+titles.join(' | '));
    if(source.height<2)throw new RangeError('每张表至少需要一行数据。');
    const offset=index?1:0;
    commands.push({kind:'sheet.copyRange',sourceSheetId:source.sheet,destinationSheetId:target,
      range:source.address(offset,0)+':'+source.address(source.height-1,source.width-1),destinationCell:'A'+destination,paste:'values'});
    destination+=source.height-offset;
    if(destination>1_048_577)throw new RangeError('追加后超出工作表行数上限。');
  }
  return {commands,headers:expected,rows:destination-2,target};
}
