import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';

type Anchor = {
  identity: string;
  formula: { type?: string; ref?: string; fixed?: boolean };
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

type Owner = Anchor & {sheetId:string; cell:string};

// P1 §18.3.1.40 assigns one formula to the whole ref. A producer may
// enumerate the cached results of several fixed arrays at a later level.
// Index the two endpoints only, never expand a sheet-sized reference.
export function fixedArrayChains() {
  type Block = {owner:Owner; start:{row:number; column:number}; size:number; width:number};
  const endpoints = new Map<string,Block>();
  let active: {block:Block; forward:boolean; index:number; child:boolean} | undefined;
  let completedSheet: string | undefined;
  function declare(owner:Owner, available:number) {
    if (!owner.formula.fixed || !owner.formula.ref || owner.declaredChild || owner.newThread) return;
    const {startCell,endCell,start,end}=parseXlsxCellRangeReference(owner.formula.ref);
    const width=end.column-start.column+1;
    const size=width*(end.row-start.row+1);
    if (startCell!==owner.cell || size<2 || size>available) return;
    const last=owner.sheetId+'!'+endCell;
    if (endpoints.has(owner.identity) || endpoints.has(last))
      throw new Error('Ambiguous XLSX calculation chain array member: '+owner.identity);
    const block={owner,start,size,width};
    endpoints.set(owner.identity,block);
    endpoints.set(last,block);
  }
  function retire(owner:Owner) {
    if (!endpoints.delete(owner.identity)) return;
    const {endCell}=parseXlsxCellRangeReference(owner.formula.ref!);
    endpoints.delete(owner.sheetId+'!'+endCell);
  }
  function consume(member:Member, explicit:boolean, cached:boolean, available:number) {
    // A level flag starts the first block. Consecutive complete blocks
    // on that sheet need no repeated flag. Keep inherited s in the AST.
    const mayStart=member.newDependencyLevel || completedSheet===member.sheetId;
    completedSheet=undefined;
    if (!active && mayStart) {
      const block=endpoints.get(member.identity);
      if (block && block.size<=available) {
        active={block,forward:block.owner.identity===member.identity,index:0,child:member.childChain};
        retire(block.owner);
      }
    }
    if (!active) return;
    const {block:{owner,start,size,width},index,forward,child}=active;
    const pos=forward ? index : size-index-1;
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
