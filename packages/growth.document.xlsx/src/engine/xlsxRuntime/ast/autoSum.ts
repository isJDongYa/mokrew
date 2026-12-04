import { formatXlsxCellReference, parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';

type Worksheet = {
  cells: readonly { reference: string; content?: { kind:string }; formula?: unknown; formulaMembership?: unknown; metadata?: unknown }[];
  mergedRanges?: readonly { reference:string }[];
};

export function planAutoSum(sheet: Worksheet, address: string): { cell: string; formula: string }[] {
  const { start,end } = parseXlsxCellRangeReference(address);
  const byReference = new Map(sheet.cells.map(cell => [cell.reference,cell]));
  const reference = (row:number,column:number) => formatXlsxCellReference({row,column});
  const occupied = (row:number,column:number) => {
    const entry = byReference.get(reference(row,column));
    return Boolean(entry?.formula || entry?.formulaMembership || entry?.metadata || entry?.content && entry.content.kind !== 'blank');
  };
  const append = (row:number,column:number,first:string,last:string) => {
    const cell = reference(row,column);
    if (occupied(row,column) || sheet.mergedRanges?.some(merge => {
      const bounds = parseXlsxCellRangeReference(merge.reference);
      return bounds.start.row <= row && bounds.end.row >= row && bounds.start.column <= column && bounds.end.column >= column;
    })) throw new Error('自动求和会覆盖已有内容：'+cell);
    return { cell, formula:'SUM('+first+':'+last+')' };
  };
  if (start.row === end.row && start.column === end.column) {
    let top = start.row - 1;
    while (top > 0 && occupied(top,start.column)) top--;
    if (top < start.row - 1) return [append(start.row,start.column,reference(top+1,start.column),reference(start.row-1,start.column))];
    let left = start.column - 1;
    while (left > 0 && occupied(start.row,left)) left--;
    if (left < start.column - 1) return [append(start.row,start.column,reference(start.row,left+1),reference(start.row,start.column-1))];
    throw new Error('所选单元格上方和左侧没有连续数据');
  }
  if (start.row === end.row) {
    const destination = end.column + Number(occupied(end.row,end.column));
    return [append(start.row,destination,reference(start.row,start.column),reference(start.row,destination-1))];
  }
  const columns = Array.from({length:end.column-start.column+1},(_,offset)=>start.column+offset);
  const destination = end.row + Number(columns.some(column => occupied(end.row,column)));
  return columns.map(column => append(destination,column,reference(start.row,column),reference(destination-1,column)));
}
