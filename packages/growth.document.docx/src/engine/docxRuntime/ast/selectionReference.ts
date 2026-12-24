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
import type { OfficeAnchor } from '@mokrew/contracts/references';
import type { DocxReadAst } from './agentView.js';
import { graphemeBoundary, graphemePageEnd } from './textPositions.js';

import { object as fields, records as list, type Fields } from '@mokrew/contracts/field-values';
type Anchor = Extract<OfficeAnchor, { format:'docx' }>;
const text = (value: unknown): string => typeof value === 'string' ? value : '';
const unavailable = () => new Error('文档选区已失效，请重新选择');

function *wordNodes(blocks: Fields[]): Generator<Fields, void, void> {
  for (const block of blocks) {
    yield block;
    for (const row of list(block.rows)) for (const cell of list(row.cells)) {
      yield cell;
      yield* wordNodes(list(cell.blocks));
    }
    for (const drawing of [...list(block.drawings), ...list(block.runs).flatMap(run => [fields(run.image), fields(run.drawing)])]) {
      const id = drawing.drawingId ?? drawing.id;
      if (id) yield { ...drawing, id };
    }
  }
}

export function readDocxReference(ast:DocxReadAst, anchor:Anchor, materialize:boolean, signal?:Pick<AbortSignal,'throwIfAborted'>) {
  const order:Fields[] = [];
  const nodes=new Map<string,Fields | null>();
  const add=(node:Fields)=>{
    const id=text(node.id);
    if (id) nodes.set(id,nodes.has(id)?null:node);
    if (node.type==='paragraph') order.push(node);
  };
  for(const node of wordNodes(list(ast.word.blocks))) {
    signal?.throwIfAborted();
    add(node);
  }
  const resolve=(id:string)=>{
    const node=nodes.get(id);
    if (node === null) throw Object.assign(new Error('文档选区有多个候选位置，请重新选择'),{code:'docx-ambiguous-reference'});
    if (!node) throw unavailable();
    return node;
  };
  const excerpts:string[]=[];
  let remaining=100_000;
  const append=(value:string)=>{
    if (!materialize || remaining<=0) return;
    if (excerpts.length) remaining--;
    if (remaining<=0) return;
    const stop=graphemePageEnd(value,0,remaining);
    if (stop>remaining) throw new RangeError('Word 选区中的单个字素超出引用长度限制');
    excerpts.push(value.slice(0,stop));
    remaining=stop<value.length?0:remaining-stop;
  };
  if (anchor.start && anchor.end) {
    const {start,end}=anchor;
    const first=order.indexOf(resolve(start.paragraphId));
    const last=order.indexOf(resolve(end.paragraphId));
    if (first<0 || last<first || first===last && end.offset<start.offset) throw unavailable();
    for (let index=first; index<=last; index++) {
      signal?.throwIfAborted();
      const value=text(order[index]?.text);
      const from=index===first?start.offset:0;
      const to=index===last?end.offset:value.length;
      if (![from,to].every(offset=>Number.isSafeInteger(offset) && offset>=0 && offset<=value.length && graphemeBoundary(value,offset)))
        throw unavailable();
      append(value.slice(from,to));
    }
  } else {
    const ids=anchor.nodes ?? [];
    if (!ids.length) throw unavailable();
    const table=anchor.tableId?resolve(anchor.tableId):undefined;
    const cells=list(table?.rows).flatMap(row=>list(row.cells));
    let selected=ids.map(resolve);
    const indices=selected.map(node=>cells.indexOf(node));
    if (table && selected.some(node=>node!==table && !cells.includes(node))) throw unavailable();
    if (indices.length===2 && indices.every(index=>index>=0)) {
      selected=cells.slice(Math.min(...indices),Math.max(...indices)+1);
    }
    for(const node of selected) {
      signal?.throwIfAborted();
      if (text(node.text)) append(text(node.text));
      const blocks=node.type==='table' ? [node] : list(node.blocks);
      for(const child of wordNodes(blocks)) if (child.type==='paragraph' && text(child.text)) append(text(child.text));
    }
  }
  signal?.throwIfAborted();
  return {text:excerpts.join('\n')};
}
