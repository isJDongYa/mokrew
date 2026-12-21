import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';

type Anchor = {
  identity: string;
  formula: { type?: string; ref?: string };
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
