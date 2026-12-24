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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type {DocxPageCheckpoint,DocxPageCursor,DocxRemainder,DocxTableCursor} from '@mokrew/docx-shared/reflow';
import type {WordFloatingPlacement} from './word-floating-layout.js';
import {markWordFootnoteContinuation} from './word-footnotes.js';
import {markWordContinuation,wordFragmentStart,wordFragmentEnd,wordTextPoint} from './word-paragraph-flow.js';
import {expandWordTableMerges} from './word-table-pagination.js';

type Outline=Omit<WordFloatingPlacement,'tableOrigin'>;
export type WordPageState=DocxPageCursor<Outline>;
export type WordPageTransfer={
  revision:number;
  environment:string | (()=>string);
  resume?:DocxPageCheckpoint<Outline>;
  after?:number;
  pause?:boolean;
  receive?:(checkpoint:DocxPageCheckpoint<Outline>)=>void;
};

export function continueParagraph(node:HTMLElement,offset:number) {
  if(offset===wordFragmentStart(node))return;
  if(offset<wordFragmentStart(node)||offset>=wordFragmentEnd(node)) throw new Error('段落续排偏移无效');
  const point=wordTextPoint(node,offset);
  const range=node.ownerDocument.createRange();
  range.selectNodeContents(node);
  range.setEnd(point.node,point.offset);
  range.deleteContents();
  markWordContinuation(node,offset);
}

const content=(parent:Element)=>[...parent.children].filter((item):item is HTMLElement=>
  item instanceof HTMLElement && !item.hasAttribute('data-word-table-shared-border'));
function remainder(parent:Element):DocxRemainder {
  const items=content(parent);
  const first=items[0];
  return {remaining:items.length,...optionalField('paragraph', first?.dataset.paragraph),offset:first ? wordFragmentStart(first) : 0};
}

function trim(parent:Element,cursor:DocxRemainder) {
  const items=content(parent);
  if(cursor.remaining<0 || cursor.remaining>items.length)throw new Error('续排内容数量无效');
  for(const item of items.slice(0,items.length-cursor.remaining))item.remove();
  const first=items[items.length-cursor.remaining];
  if(first?.dataset.paragraph!==cursor.paragraph)throw new Error('续排段号不匹配');
  if(first&&cursor.offset)continueParagraph(first,cursor.offset);
}

export function noteCursor(node:HTMLElement) {
  const id=node.dataset.wordNoteKey, content=node.querySelector('.word-note-content');
  if(!id||!content)throw new Error('无法保存未完整生成的脚注');
  return {id,continued:node.hasAttribute('data-word-footnote-continuation'),
    ...remainder(content)};
}

export function continueNote(node:HTMLElement,saved:WordPageState['notes'][number]){
  const content=node.querySelector('.word-note-content');
  if(!content)throw new Error('无法恢复脚注内容');
  trim(content,saved);
  if(saved.continued)markWordFootnoteContinuation(node);
  return node;
}

function tableIdentifier(value:string|undefined) {
  if(value===undefined)throw new Error('无法保存缺少行或单元格编号的表格');
  return value;
}

export function tableCursor(rows:HTMLTableRowElement[],index:number,expansions:DocxTableCursor['expansions']):DocxTableCursor{
  const row=itemAt(rows, index);
  const continued=row.dataset.wordRowFragment==='continuation';
  return {row:index,rowId:tableIdentifier(row.dataset.wordRow),continued,expansions:expansions.slice(),cells:Array.from(row.cells,c=>({
    id:tableIdentifier(c.dataset.wordCell),column:Number(c.dataset.wordColumn),span:c.colSpan,...remainder(c) }))};
}

export function continueTable(rows:HTMLTableRowElement[],saved:DocxTableCursor,expanded:Set<HTMLTableRowElement>) {
  for(const [from,to,headers] of saved.expansions) {
    const group=rows.slice(from,to);
    if(!expandWordTableMerges(group,headers))throw new Error('无法恢复纵向合并单元格');
    for(const row of group)expanded.add(row);
  }
  const row=rows[saved.row];
  if(!row||row.dataset.wordRow!==saved.rowId||row.cells.length!==saved.cells.length)throw new Error('续表行号不匹配');
  for(const [index,cell]of [...row.cells].entries()){
    const track=itemAt(saved.cells, index);
    if(cell.dataset.wordCell!==track.id || cell.colSpan!==track.span || Number(cell.dataset.wordColumn)!==track.column)
      throw new Error('续表网格不匹配');
    if(!saved.continued)continue;
    trim(cell,track);
    cell.style.verticalAlign='top';
    for(const edge of cell.querySelectorAll(':scope > [data-word-table-shared-border="top"]'))edge.remove();
  }
  if(saved.continued){
    row.style.height='';
    row.dataset.wordRowFragment='continuation';
  }
}
