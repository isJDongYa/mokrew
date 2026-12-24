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
import {createHash} from 'node:crypto';
import {cellOffset} from './gridIndex.js';
import {formatXlsxCellReference,MAX_XLSX_COLUMN,MAX_XLSX_ROW,parseXlsxCellRangeReference,parseXlsxCellReference} from '../spreadsheet/cellReference.js';

type SourceCell={
  row:number;column:number;reference:string;content?:{kind:string;index?:number};formula?:{kind:string};
  formulaMembership?:unknown;metadata?:unknown;phonetic?:unknown;
};
type Worksheet={
  id:string;opaqueSource?:boolean;partPath?:string;cells:readonly SourceCell[];
  mergedRanges?:readonly {reference:string}[];
};
type Source={
  worksheets:ReadonlyMap<string,Worksheet>;sharedStrings:readonly unknown[];
  workbook:{properties:{dateSystem:string};advancedData?:{pivotTables?:readonly {sourcePart:string;location?:{reference?:string}}[]}};
};
type Area={sheetId:string;startCell:string;rowCount:number;columnCount:number};
type Confirmation={targetDigest?:string;allowOverwrite?:boolean};

// Review the AST, including formulas with blank displays and occupied cells
// which will be cleared by an empty field. Never infer occupancy from the grid.
export function delimitedTarget(ast:Source,area:Area,split?:{inPlace:boolean;input:unknown}){
  const {sheetId,startCell,rowCount,columnCount}=area;
  const sheet=ast.worksheets.get(sheetId);
  if (!sheet || sheet.opaqueSource) throw new Error('The import worksheet is unavailable');
  const start=parseXlsxCellReference(startCell);
  const last={row:start.row+rowCount-1,column:start.column+columnCount-1};
  if(!Number.isSafeInteger(rowCount)||rowCount<1||!Number.isSafeInteger(columnCount)||columnCount<1||
      rowCount*columnCount>(split?1_000_000:50_000)||last.row>MAX_XLSX_ROW||last.column>MAX_XLSX_COLUMN)
    throw new RangeError('The import range exceeds the worksheet or operation size');
  const overlaps=(ref:string)=>{
    const range=parseXlsxCellRangeReference(ref);
    return range.start.row<=last.row&&range.end.row>=start.row&&range.start.column<=last.column&&range.end.column>=start.column;
  };
  if(sheet.mergedRanges?.some(item=>overlaps(item.reference)))throw new Error('The output overlaps a merged range');
  if(ast.workbook.advancedData?.pivotTables?.some(pivot=>pivot.sourcePart===sheet.partPath&&pivot.location?.reference&&overlaps(pivot.location.reference)))
    throw new Error('The output overlaps a PivotTable');
  const endCell=formatXlsxCellReference(last);
  const destination=startCell===endCell?startCell:startCell+':'+endCell;
  const digest=createHash('sha256').update(JSON.stringify([sheetId,destination,ast.workbook.properties.dateSystem]));
  if(split)digest.update(JSON.stringify(split.input));
  const collisions:string[]=[];
  for(let i=cellOffset(sheet.cells,start);i<sheet.cells.length;i++){
    const cell=itemAt(sheet.cells, i);
    if(cell.row>last.row)break;
    if(cell.column<start.column||cell.column>last.column)continue;
    if(cell.formulaMembership||cell.formula&&cell.formula.kind!=='normal')throw new Error('The output overlaps a grouped formula');
    if(!cell.formula&&(!cell.content||cell.content.kind==='blank')&&!cell.metadata&&!cell.phonetic)continue;
    const shared=cell.content?.kind==='sharedString'&&cell.content.index!==undefined?ast.sharedStrings[cell.content.index]:undefined;
    digest.update(JSON.stringify([cell.reference,cell.formula,cell.content,shared,cell.metadata,cell.phonetic]));
    if(!split?.inPlace||cell.column!==start.column)collisions.push(cell.reference);
  }
  return {destination,targetDigest:digest.digest('hex'),collisions:collisions.slice(0,100),collisionCount:collisions.length};
}

export function checkDelimitedTarget(plan:Pick<ReturnType<typeof delimitedTarget>,'targetDigest'|'collisions'|'collisionCount'>,
  confirmation:Confirmation,kind:'split'|'import'){
  if(!confirmation || typeof confirmation!=='object' || (kind==='import'||confirmation.targetDigest!==undefined)
      &&confirmation.targetDigest!==plan.targetDigest)
    throw Object.assign(new Error('导入或分列的源数据或目标已变更，请刷新预览。'),{code:'XLSX_IMPORT_CHANGED'});
  if(plan.collisionCount&&confirmation.allowOverwrite!==true)
    throw new Error('XLSX '+kind+' would overwrite '+plan.collisions.join(', '));
}
