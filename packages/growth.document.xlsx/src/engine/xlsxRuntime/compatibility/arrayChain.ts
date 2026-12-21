import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';

type Anchor = {
  identity: string;
  formula: { type?: string; ref?: string; fixed?: boolean };
  declaredChild?: boolean;
  newThread: boolean;
};
type Member = {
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

// P1 §18.3.1.40 identifies one formula over the master's ref. Some fixed
// arrays also enumerate the entire result in the next calculation level,
// from the bottom-right cell back to the master. A mere in-range address
// does not establish this representation.
export function fixedArrayChain(anchor: (Anchor & {sheetId:string; cell:string}) | undefined, available:number) {
  if (!anchor?.formula.fixed || !anchor.formula.ref || anchor.declaredChild || anchor.newThread) return;
  const {startCell,start,end}=parseXlsxCellRangeReference(anchor.formula.ref);
  const width=end.column-start.column+1;
  const size=width*(end.row-start.row+1);
  if (startCell!==anchor.cell || size<2 || size>available) return;
  let remaining=size;
  return {
    formula:anchor.formula,
    get complete() {return remaining===0;},
    accept(member: Member & {sheetId:string}, cached:boolean) {
      const position=remaining-1;
      if (member.sheetId!==anchor.sheetId || member.childChain || member.declaredArray || member.newThread ||
          member.newDependencyLevel!==(remaining===size) || (position>0 && !cached)) return false;
      const expected=formatXlsxCellReference({row:start.row+Math.floor(position/width),column:start.column+position%width});
      if (member.cell!==expected) return false;
      remaining--;
      return true;
    },
  };
}
