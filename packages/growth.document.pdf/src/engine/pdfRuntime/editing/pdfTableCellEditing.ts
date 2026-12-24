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
import { type Check, shape, text, finite, optional, isObject, list } from '@mokrew/contracts/response-checks';
import { isBox } from '@mokrew/contracts/pdf-values';
import { optionalField, isList, itemAt } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import {isDeepStrictEqual} from 'node:util';
import {readPdfSemanticAst} from '../document/pdfSemanticAst.js';
import {approvedPdfTableBounds,pdfTableBoundaryReview} from '../document/pdfTableBoundaryReview.js';

type Ast=Parameters<typeof readPdfSemanticAst>[0];
type Request=Record<string,unknown>;
type Box=[number,number,number,number];
type Run={text:string;source:string;rect:Box;style?:unknown;editTarget?:Request};
type Cell={
  id:string;rowIndex:number;columnIndex:number;role:string;confidence:string;evidence:string;
  text:string;rect:Box;parts:Run[];widgets?:unknown[];
};

const validRun=shape({text,source:text,rect:isBox,style:optional(isObject),editTarget:optional(isObject)});
const validCell=shape({
  id:text,rowIndex:finite,columnIndex:finite,role:text,confidence:text,evidence:text,
  text,rect:isBox,parts:list(validRun),widgets:optional(isList),
});
const validObstacle=shape({rect:isBox,occurrenceId:optional(text)});
function project<T>(results:readonly unknown[],valid:Check<T>): T[] {
  return results.map(row=>{
    if(!valid(row))throw refusal('表格来源或相邻内容不完整，无法安全写入。');
    return row;
  });
}
function refusal(message:string) {
  return Object.assign(new Error(message),{code:'PDF_TABLE_EDIT_CONFLICT'});
}

function boxValid(rect:Box) {
  return Array.isArray(rect)&&rect.length===4&&rect.every(Number.isFinite)&&rect[0]<rect[2]&&rect[1]<rect[3];
}

function within(bounds:Box,rect:Box) {
  return boxValid(rect)&&boxValid(bounds)&&bounds[0]+.5<=rect[0]&&bounds[1]+.5<=rect[1]&&
    rect[2]<=bounds[2]-.5&&rect[3]<=bounds[3]-.5;
}

function overlaps(a:Box,b:Box) {
  return !boxValid(b) || (a[2]>b[0] && a[0]<b[2] && a[3]>b[1] && a[1]<b[3]);
}

// Inferred cells are read-only projections. Resolve the cell again on the live AST,
// then stage one native operation. Geometry checks happen before publication.
export function planPdfTableEdit(base:Ast,request:Request,environmentBonds: PdfEnvironment | undefined) {
  const {pageNumber:page,documentId,revision,tableId,tableRow,tableColumn,text,confirmInferred}=request;
  if (documentId!==base.documentId || revision!==base.revision || !Number.isSafeInteger(page) ||
      typeof tableId!=='string' || !Number.isSafeInteger(tableRow) || !Number.isSafeInteger(tableColumn)) {
    throw refusal('请在当前 PDF 修订中重新选择单元格。');
  }
  if (confirmInferred!==true) throw refusal('请先单独确认修改推断表格。');
  if (typeof text!=='string' || !text.trim() || text.length>4096 || /[\r\n\t\u0000]/u.test(text)) {
    throw refusal('请选择单行且非空的替换内容。');
  }
  const query=(ast:Ast,scope:string,params:Request={})=>{
    const result=readPdfSemanticAst(ast,{scope,page,order:scope==='tables'?'reading':'drawing',limit:100,...params},{...optionalField('environmentBonds', environmentBonds)});
    if(!('items' in result) || !result.complete || !result.items || result.errors?.length || result.tableWarnings?.length) {
      throw refusal('表格来源或相邻内容不完整，无法安全写入。');
    }
    return result.items;
  };
  const cells:Cell[]=project(query(base,'tables',{tableId,tableRow,tableColumn}),validCell);
  const cell=cells[0],part=cell?.parts[0];
  const approved=request.columnEdges!==undefined||request.confirmBoundaries!==undefined||request.cellId!==undefined
    ? approvedPdfTableBounds(pdfTableBoundaryReview(base,page,{...optionalField('environmentBonds', environmentBonds)}),request):undefined;
  const bounds=approved?.rect??cell?.rect;
  if(cells.length!==1 || !cell || !bounds || cell.role!=='TD' ||
      (approved ? cell.id!==approved.cellId : cell.confidence!=='inferred') || cell.widgets?.length ||
      cell.parts.length!==1 || part?.source!=='native' || !part.editTarget || part.text!==cell.text ||
      !within(bounds,part.rect)) {
    throw refusal('需要唯一可编辑的原生单行正文，表头、表单、合并格和不确定范围不可直接替换。');
  }
  const target=part.editTarget;
  const originalBounds=bounds,originalCell=cell;
  const previous:Run[]=project(query(base,'text'),validRun);
  const index=previous.findIndex(run=>isDeepStrictEqual(run.editTarget,target));
  if (index===-1 || itemAt(previous, index).text!==cell.text || !isDeepStrictEqual(itemAt(previous, index).rect,part.rect)) {
    throw refusal('单元格无法完整对应原生文字。');
  }
  const obstacles=project(query(base,'objects'),validObstacle)
    .filter(item=>!approved?.backing||item.occurrenceId!==approved.backing);
  const annotations=project(query(base,'annotations'),validObstacle);
  const command={kind:'pdf.replaceText',target,pageNumber:page,text,flow:'inline'};
  function verify(ast:Ast) {
    const next=project(query(ast,'text'),validRun);
    const run=next[index];
    if (next.length!==previous.length || !run || run.text!==text || run.source!=='native' ||
        !isDeepStrictEqual(previous[index]?.style,run.style) || !within(originalBounds,run.rect)) {
      throw refusal('内容超出原单元格边界或无法原位写回。');
    }
    const current=project(query(ast,'tables',{tableId,tableRow,tableColumn}),validCell);
    if (current.length!==1 || current[0]?.text!==text || current[0].confidence!==originalCell.confidence ||
        approved&&current[0].id!==approved.cellId) {
      throw refusal('替换后无法确认单元格归属。');
    }
    if ([...obstacles,...annotations].some(obstacle=>overlaps(run.rect,obstacle.rect))) {
      throw refusal('内容与现有边线或对象冲突。');
    }
    for(const [i,other] of next.entries()) {
      if(i===index) continue;
      const original=itemAt(previous, i);
      if(other.text!==original.text || !isDeepStrictEqual(other.rect,original.rect) ||
        !isDeepStrictEqual(other.style,original.style) || overlaps(run.rect,other.rect)) {
        throw refusal('替换会改变或遮挡相邻内容。');
      }
    }
  }
  return {command,verify};
}
