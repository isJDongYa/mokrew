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
import { childOoxmlElements, getOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { bookmarkContains, bookmarkLocations, type Bookmark } from '../ast/bookmarkRange.js';

type Node = import('@mokrew/document/opc/ooxml/index').OoxmlXmlElement;
type Blocks = Parameters<typeof bookmarkLocations>[0];
type Boundary = {marker:Node; inTable?:boolean; paragraphId?:string; offset?:number; at:number};
const attr = (node:Node,key:string):string|undefined => getOoxmlAttribute(node,node.name.namespaceUri,key);

/** Read in XML order. In particular a row can carry both range markers
 * outside the paragraphs and even outside its cells (§17.13.6.2). */
export function readWordBookmarks(body:Node, ids:WeakMap<Node,string>,
    offsets:WeakMap<Node,Map<Node,number>>|undefined, blocks:Blocks):Bookmark[] {
  const boundaries:Boundary[] = [];
  const paragraphs:string[] = [];
  const ns = body.name.namespaceUri;
  function visit(node:Node,inTable=false) {
    if (node.name.namespaceUri === ns) {
      const name = node.name.localName;
      if (name === 'tbl') inTable=true;
      if (name === 'p') {
        const paragraphId = ids.get(node);
        if (!paragraphId) return;
        for (const [marker,offset] of offsets?.get(node) ?? [])
          boundaries.push({marker,inTable,paragraphId,offset,at:paragraphs.length});
        paragraphs.push(paragraphId);
        return;
      }
      if (name === 'bookmarkStart' || name === 'bookmarkEnd') {
        boundaries.push({marker:node,inTable,at:paragraphs.length});
        return;
      }
      if (name.endsWith('Pr')) return;
    }
    for (const child of childOoxmlElements(node,undefined,undefined)) visit(child,inTable);
  }
  visit(body);
  const result:Bookmark[] = [];
  const active = new Map<string,{mark:Bookmark; start:Boundary}>();
  const names = new Map<string,string>();
  for (const item of boundaries) {
    const id = attr(item.marker,'id');
    if (!id) continue;
    if (item.marker.name.localName === 'bookmarkStart') {
      const name = attr(item.marker,'name');
      const startParagraphId = item.paragraphId ?? paragraphs[item.at] ?? paragraphs.at(-1);
      if (!name || !startParagraphId) continue;
      const startOffset = item.offset ?? (item.at === paragraphs.length
        ? bookmarkLocations(blocks).byId.get(startParagraphId)?.length ?? 0 : 0);
      const mark:Bookmark = {id,name,startParagraphId,startOffset};
      const key = name.toLowerCase();
      const earlier = names.get(key);
      if (earlier !== undefined) mark.shadowedBy = earlier;
      else names.set(key,id);
      active.set(id,{mark,start:item});
      result.push(mark);
      continue;
    }
    const open = active.get(id);
    if (!open) continue;
    active.delete(id);
    const {mark,start} = open;
    const collapsed = start.at === item.at && !item.paragraphId;
    const endParagraphId = collapsed ? mark.startParagraphId : item.paragraphId ?? paragraphs[item.at-1];
    if (!endParagraphId) continue;
    mark.endParagraphId = endParagraphId;
    const endOffset = collapsed ? mark.startOffset : item.offset ??
      bookmarkLocations(blocks).byId.get(mark.endParagraphId)?.length;
    if(endOffset!==undefined)mark.endOffset=endOffset;
    const colFirst = attr(start.marker,'colFirst'), colLast = attr(start.marker,'colLast');
    if (colFirst === undefined && colLast === undefined) continue;
    if (colFirst === undefined || colLast === undefined) {
      mark.columnIssue = 'incomplete';
      continue;
    }
    const {byId,locations} = bookmarkLocations(blocks);
    const from = byId.get(mark.startParagraphId), to = byId.get(mark.endParagraphId);
    const table = from?.cell?.table;
    if (!start.inTable || !item.inTable || !from || !to || !table || table !== to.cell?.table) {
      mark.columnIssue = 'outside-table';
      continue;
    }
    const first = Number(colFirst), last = Number(colLast);
    if (!/^\+?\d+$/u.test(colFirst) || !/^\+?\d+$/u.test(colLast) || first > last || last >= table.width) {
      mark.columnIssue = 'out-of-range';
      continue;
    }
    mark.columns = {tableId:table.id,first,last};
    let left = from.index, right = to.index;
    while (left <= right && !bookmarkContains(blocks,mark,itemAt(locations, left).id)) left++;
    while (right >= left && !bookmarkContains(blocks,mark,itemAt(locations, right).id)) right--;
    if (right < left) { mark.columnIssue = 'empty'; continue }
    if (left !== from.index) {
      mark.startParagraphId = itemAt(locations, left).id;
      mark.startOffset = 0;
    }
    if (right !== to.index) {
      mark.endParagraphId = itemAt(locations, right).id;
      mark.endOffset = itemAt(locations, right).length;
    }
  }
  return result;
}
