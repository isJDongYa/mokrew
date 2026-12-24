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
import { isList, isObject, object } from './fields.js';
// Document-order ranges are shared by the editor and the native model. A
// named editor or a column grant never implies unrestricted body access.
type Point = {paragraphId:string;offset:number};
type Grant = {start:Point;end:Point};
type Records = Record<string,unknown>;
type Word = {blocks?:unknown;editableRanges?:unknown;settings?:unknown};
const rows = (value:unknown): Records[] => isList(value) ? value.filter(isObject) : [];

export function wordPermissionOrder(word: Word) {
  const order=new Map<string,number>();
  function visit(blocks: unknown): void {
    for(const block of rows(blocks)){
      if(block.type==='paragraph' && typeof block.id==='string') order.set(block.id,order.size);
      if(block.type==='table') for(const row of rows(block.rows)) for(const cell of rows(row.cells)) visit(cell.blocks);
    }
  }
  visit(word.blocks);
  return order;
}

function point(value:unknown):value is Point {
  return isObject(value) && typeof value.paragraphId==='string' && typeof value.offset==='number'
    && Number.isSafeInteger(value.offset) && value.offset>=0;
}

export function wordPublicRanges(word: Word):Grant[]{
  return rows(word.editableRanges).flatMap(r=>r.group==='everyone' && !r.editor &&
    r.colFirst===undefined && r.colLast===undefined && point(r.start) && point(r.end)
    ? [{start:r.start,end:r.end}] : []);
}

export function wordReadOnlyPermission(word: Word) {
  const protection=object(object(word.settings).documentProtection);
  if (!protection?.enforcement || protection.edit!=='readOnly') return;
  const order=wordPermissionOrder(word);
  const ranges=wordPublicRanges(word);
  const allows=(id:unknown,from:unknown,to:unknown)=>{
    if(typeof id!=='string' || typeof from!=='number' || typeof to!=='number' || !Number.isSafeInteger(from) ||
      !Number.isSafeInteger(to) || from<0 || to<from)return false;
    const selected=order.get(id);
    if(selected===undefined)return false;
    return ranges.some(({start,end})=>{
      const first=order.get(start.paragraphId),last=order.get(end.paragraphId);
      return first!==undefined && last!==undefined && (first<selected || first===selected && start.offset<=from)
        && (last>selected || last===selected && to<=end.offset);
    });
  };
  function comparison(edit: Records) {
    if (edit.kind!=='text' && edit.kind!=='run-format') return false;
    if (protection?.formatting && (edit.kind==='run-format' || rows(edit.runs).some(run=>Object.keys(run).some(k=>k!=='text')))) return false;
    return allows(edit.paragraphId,edit.start,edit.end);
  }
  return {allows,comparison};
}
