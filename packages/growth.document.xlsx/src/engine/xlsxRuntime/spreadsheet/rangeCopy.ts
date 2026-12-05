import { diffXlsxPartState, snapshotXlsxPartState } from '../opc/partTrees.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from './cellReference.js';
import { applyXlsxCopyCellEdit, conditionalFormattingTransfer } from './cellTransferEditor.js';
import { applyXlsxSetConditionalFormattingRuleEdit } from './conditionalFormattingEditor.js';
import { applyXlsxMergeCellsEdit, applyXlsxUnmergeCellsEdit } from './mergedCellEditor.js';
import { xlsxRangeMoveBounds } from './rangeMove.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';

type Address = { row: number; column: number };
type Rectangle = { start: Address; end: Address };
const intersection = (a: Rectangle, b: Rectangle): Rectangle | undefined => {
  const start = { row: Math.max(a.start.row,b.start.row), column: Math.max(a.start.column,b.start.column) };
  const end = { row: Math.min(a.end.row,b.end.row), column: Math.min(a.end.column,b.end.column) };
  if (start.row <= end.row && start.column <= end.column) return { start,end };
};
const complete = (bounds: Rectangle, part: Rectangle) => intersection(bounds,part)
  && bounds.start.row <= part.start.row && bounds.start.column <= part.start.column
  && bounds.end.row >= part.end.row && bounds.end.column >= part.end.column;

export function applyXlsxRangeCopy(entries: Map<string,Uint8Array>, command: Record<string,unknown>): readonly string[] {
  const { sourceSheetId,destinationSheetId,source,destination,height,width } = xlsxRangeMoveBounds(command);
  const same = sourceSheetId === destinationSheetId;
  const rowDelta = destination.start.row-source.start.row;
  const columnDelta = destination.start.column-source.start.column;
  if (same && !rowDelta && !columnDelta) return [];
  const workbook = parseXlsxWorkbookModel(entries);
  for (const id of [sourceSheetId,destinationSheetId]) {
    const sheet = workbook.sheets.find((sheet: {id: string})=>sheet.id===id);
    if (!sheet || sheet.kind !== 'worksheet' || sheet.capabilities.content !== 'grid-read-write') {
      throw new Error('完整粘贴需要可编辑的工作表。');
    }
  }
  const origin = parseXlsxWorksheetModel(entries,sourceSheetId,{});
  const target = same ? origin : parseXlsxWorksheetModel(entries,destinationSheetId,{});
  const before = snapshotXlsxPartState(entries);
  const shift = (address: Address) => formatXlsxCellReference({row:address.row+rowDelta,column:address.column+columnDelta});
  const shiftRange = ({start,end}: Rectangle) => {
    const from = shift(start), to = shift(end);
    return from===to ? from : from+':'+to;
  };
  const merges = new Set<string>();
  for (const merge of origin.mergedRanges) {
    const bounds: Rectangle = parseXlsxCellRangeReference(merge.reference);
    if (!intersection(source,bounds)) continue;
    if (!complete(source,bounds)) throw new Error('请复制完整的合并区域。');
    merges.add(shiftRange(bounds));
  }
  for (const merge of target.mergedRanges) {
    const range = merge.reference;
    const bounds: Rectangle = parseXlsxCellRangeReference(range);
    if (!intersection(destination,bounds)) continue;
    if (!complete(destination,bounds)) throw new Error('粘贴位置包含跨边界的合并单元格。');
    if (merges.delete(range)) continue;
    applyXlsxUnmergeCellsEdit(entries,{sheetId:destinationSheetId,range},undefined);
  }

  const order = Array.from({length:height*width},(_,index)=>index);
  if (same && (rowDelta>0 || rowDelta===0 && columnDelta>0)) order.reverse();
  for (const index of order) {
    const reference = {row:source.start.row+Math.floor(index/width),column:source.start.column+index%width};
    applyXlsxCopyCellEdit(entries,{sourceSheetId,destinationSheetId,sourceCell:formatXlsxCellReference(reference),
      destinationCell:shift(reference),paste:'all'}, { deferConditionalFormatting: true });
  }
  for (const range of merges) applyXlsxMergeCellsEdit(entries,{sheetId:destinationSheetId,range},undefined);
  let priority = Math.max(0,...target.conditionalFormattingRules.map((rule: {priority:number})=>rule.priority));
  for (const rule of origin.conditionalFormattingRules.slice().sort((a: {priority:number},b: {priority:number})=>a.priority-b.priority)) {
    const original: Rectangle[] = rule.ranges.map(parseXlsxCellRangeReference);
    const clipped = original.map(area=>intersection(source,area)).filter((part): part is Rectangle=>Boolean(part));
    if (!clipped.length) continue;
    const start = clipped[0]!.start;
    const anchor = original[0]!.start;
    const shifted = clipped.map(shiftRange);
    if (same && shifted.every(range=>rule.ranges.includes(range))) continue;
    applyXlsxSetConditionalFormattingRuleEdit(entries,conditionalFormattingTransfer(rule,destinationSheetId,
      shifted,null,start.row+rowDelta-anchor.row,start.column+columnDelta-anchor.column,++priority),undefined);
  }
  return diffXlsxPartState(before, entries);
}
