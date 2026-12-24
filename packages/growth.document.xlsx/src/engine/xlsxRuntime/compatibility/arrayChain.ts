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
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';

type Anchor = {
  identity: string;
  formula: { type?: string; ref?: string; fixed?: boolean; cached?: boolean };
  declaredChild?: boolean;
  newThread: boolean;
};
type Member = {
  sheetId: string;
  declaredChild?: boolean;
  identity: string;
  cell: string;
  childChain: boolean;
  declaredArray: boolean;
  newDependencyLevel: boolean;
  newThread: boolean;
};

// An explicit array entry can be immediately followed by its own child.
// A producer can omit s on a parent. Retain ISO inheritance on the records
// themselves and require an effective child flag on the second entry.
export function isArrayChainChild(anchor: Anchor | undefined, member: Member): boolean {
  if (!anchor || anchor.identity !== member.identity || anchor.declaredChild || anchor.newThread
    || !member.childChain || member.declaredArray || member.newDependencyLevel || member.newThread)
    return false;
  const { type, ref } = anchor.formula;
  return type === 'array' && !!ref && parseXlsxCellRangeReference(ref).startCell === member.cell;
}

type Owner = Anchor & {sheetId:string; cell:string; newDependencyLevel:boolean};

// P1 §18.3.1.40 assigns one formula to the whole ref. A producer may
// enumerate the cached results of several fixed arrays at a later level.
// Index the two endpoints only, never expand a sheet-sized reference.
export function fixedArrayChains() {
  type Block = {owner:Owner; start:{row:number; column:number}; size:number; width:number};
  const endpoints = new Map<string,Block>();
  let active: {block:Block; order:'forward'|'reverse'|'owner-first'; index:number; child:boolean} | undefined;
  let paired: Owner | undefined;
  let pairedSheet: string | undefined;
  let completedSheet: string | undefined;
  function declare(owner:Owner, available:number) {
    const continues=pairedSheet===owner.sheetId;
    pairedSheet=undefined;
    if (!owner.formula.fixed || !owner.formula.ref || owner.declaredChild || owner.newThread) return;
    const {startCell,endCell,start,end}=parseXlsxCellRangeReference(owner.formula.ref);
    const width=end.column-start.column+1;
    const size=width*(end.row-start.row+1);
    if (startCell!==owner.cell || size>available) return;
    if (size===1) {
      // A level can consist of adjacent declaration/result pairs for
      // single-cell fixed arrays. Preserve an omitted child marker as
      // omitted. Only continue a run started at a real level boundary.
      if (owner.formula.cached && (owner.newDependencyLevel || continues)) paired=owner;
      return;
    }
    const last=owner.sheetId+'!'+endCell;
    if (endpoints.has(owner.identity) || endpoints.has(last))
      throw new Error('Ambiguous XLSX calculation chain array member: '+owner.identity);
    const block={owner,start,size,width};
    endpoints.set(owner.identity,block);
    endpoints.set(last,block);
  }
  function retire(owner:Owner) {
    if (!owner.formula.ref || !endpoints.delete(owner.identity)) return;
    const {endCell}=parseXlsxCellRangeReference(owner.formula.ref);
    endpoints.delete(owner.sheetId+'!'+endCell);
  }
  function consume(member:Member, explicit:boolean, cached:boolean, available:number) {
    const single=paired;
    paired=undefined;
    if (!explicit || !member.declaredArray || member.newThread || member.declaredChild) pairedSheet=undefined;
    if (single && single.identity===member.identity && explicit && member.declaredChild===undefined &&
        !member.childChain && !member.declaredArray && !member.newThread && !member.newDependencyLevel) {
      pairedSheet=single.sheetId;
      return single.formula;
    }
    // A level flag starts the first block. Consecutive complete blocks
    // on that sheet need no repeated flag. Keep inherited s in the AST.
    const mayStart=member.newDependencyLevel || completedSheet===member.sheetId;
    completedSheet=undefined;
    if (!active && mayStart) {
      const block=endpoints.get(member.identity);
      if (block && block.size<=available) {
        active={block,order:block.owner.identity===member.identity?'forward':'reverse',index:0,child:member.childChain};
        retire(block.owner);
      }
    }
    if (!active) return;
    const {block:{owner,start,size,width},index,child}=active;
    // A master may head a block whose remaining cells are listed
    // bottom-right first. Select once, then require the exact sequence.
    if (owner.formula.ref && index===1 && active.order==='forward' && size>2 &&
        member.cell===parseXlsxCellRangeReference(owner.formula.ref).endCell)
      active.order='owner-first';
    const pos=active.order==='forward' ? index : active.order==='owner-first' ? size-index : size-index-1;
    const expected=formatXlsxCellReference({row:start.row+Math.floor(pos/width),column:start.column+pos%width});
    if (!explicit || member.sheetId!==owner.sheetId || member.cell!==expected || (pos>0 && !cached) ||
        member.declaredChild || member.childChain!==child || member.declaredArray || member.newThread ||
        (index>0 && member.newDependencyLevel))
      throw new Error('Invalid XLSX calculation chain array member: '+member.identity);
    if (++active.index===size) {
      completedSheet=owner.sheetId;
      active=undefined;
    }
    return owner.formula;
  }
  return {declare,retire,consume};
}
