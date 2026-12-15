import { diffXlsxPartState, snapshotXlsxPartState } from '../opc/partTrees.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from './cellReference.js';
import { applyAssociatedCommentTransfer, applyXlsxCopyCellEdit, conditionalFormattingTransfer, dataValidationEdit } from './cellTransferEditor.js';
import { applyXlsxSetConditionalFormattingRuleEdit } from './conditionalFormattingEditor.js';
import { applyXlsxDeleteDataValidationEdit, applyXlsxSetDataValidationEdit } from './dataValidationEditor.js';
import { applyXlsxMergeCellsEdit, applyXlsxUnmergeCellsEdit } from './mergedCellEditor.js';
import { xlsxRangeMoveBounds } from './rangeMove.js';
import { subtractXlsxRectangle } from './rangeMoveRules.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { applyXlsxWorksheetColumnPropertiesEdits, applyXlsxWorksheetRowPropertiesEdits } from './worksheetDimensionEditor.js';
import { parseXlsxWorksheetModel } from './worksheetModel.js';

type Address = { row: number; column: number };
type Rectangle = { start: Address; end: Address };
type Transfer = ReturnType<typeof xlsxRangeMoveBounds>;
type RowProperties = { index:number; styleIndex?:number; customFormat?:boolean; height?:number; customHeight?:boolean };
type ColumnProperties = { min:number; max:number; styleIndex?:number; width?:number; customWidth?:boolean; bestFit?:boolean };
type Worksheet = ReturnType<typeof parseXlsxWorksheetModel> & { rows:readonly RowProperties[]; columnRanges:readonly ColumnProperties[] };
const intersection = (a: Rectangle, b: Rectangle): Rectangle | undefined => {
  const start = { row: Math.max(a.start.row,b.start.row), column: Math.max(a.start.column,b.start.column) };
  const end = { row: Math.min(a.end.row,b.end.row), column: Math.min(a.end.column,b.end.column) };
  if (start.row <= end.row && start.column <= end.column) return { start,end };
};
const complete = (bounds: Rectangle, part: Rectangle) => intersection(bounds,part)
  && bounds.start.row <= part.start.row && bounds.start.column <= part.start.column
  && bounds.end.row >= part.end.row && bounds.end.column >= part.end.column;
const contains = ({start,end}:Rectangle,cell:Address) => start.row<=cell.row && cell.row<=end.row
  && start.column<=cell.column && cell.column<=end.column;
const rangeText = ({start,end}:Rectangle) => {
  const first = formatXlsxCellReference(start), last = formatXlsxCellReference(end);
  return first===last ? first : first+':'+last;
};

export function applyXlsxRangeCopy(entries: Map<string,Uint8Array>, command: Record<string,unknown>): readonly string[] {
  const transfer = xlsxRangeMoveBounds(command);
  const { sourceSheetId,destinationSheetId,source,destination,height,width,axis } = transfer;
  const paste = command.paste ?? 'all';
  if (!['all','values','formulas','formats','validation','column-widths','comments'].includes(String(paste))) {
    throw new Error('请选择适用于整行列的粘贴选项。');
  }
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
  const shiftRange = ({start,end}: Rectangle) => rangeText({start:{row:start.row+rowDelta,column:start.column+columnDelta},
    end:{row:end.row+rowDelta,column:end.column+columnDelta}});
  if (paste==='comments') {
    if (target.protection?.sheet && target.protection.objects!==false)
      throw new Error('工作表受保护，无法复制批注。');
    // Use the existing native transfer for VML notes and threaded comments. Its two
    // immutable worksheet snapshots preserve the original source during overlaps.
    const notes=new Set<string>();
    for(const item of [...origin.comments,...origin.reviewConversations]){
      if(contains(source,parseXlsxCellReference(item.reference)))notes.add(item.reference);
    }
    if(notes.size>1000)throw new RangeError('单次最多复制 1000 条批注。');
    for(const sourceCell of notes){
      applyAssociatedCommentTransfer(entries,{kind:'copy',paste:'all',sourceSheetId,destinationSheetId,sourceCell,
        destinationCell:shift(parseXlsxCellReference(sourceCell))},origin,target);
    }
    return diffXlsxPartState(before,entries);
  }
  if (paste==='column-widths') {
    if (axis!=='column') throw new Error('仅列宽粘贴需要整列作为源范围。');
    copyAxisProperties(entries,origin,target,transfer,paste);
    return diffXlsxPartState(before,entries);
  }
  const merges = new Set<string>();
  for (const merge of paste==='all' ? origin.mergedRanges : []) {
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
    if (paste==='all' && !merges.delete(range)) applyXlsxUnmergeCellsEdit(entries,{sheetId:destinationSheetId,range},undefined);
  }

  const order = paste==='validation' ? [] : axis ? sparseXlsxRangeCopyCells(origin,target,transfer,paste==='all')
    : Array.from({length:height*width},(_,index)=>({row:source.start.row+Math.floor(index/width),column:source.start.column+index%width}));
  if (same && (rowDelta>0 || rowDelta===0 && columnDelta>0)) order.reverse();
  for (const reference of order) {
    applyXlsxCopyCellEdit(entries,{sourceSheetId,destinationSheetId,sourceCell:formatXlsxCellReference(reference),
      destinationCell:shift(reference),paste}, { deferConditionalFormatting:true,deferRangeRules:Boolean(axis) });
  }
  if (axis) {
    if (paste==='all' || paste==='formats') copyAxisProperties(entries,origin,target,transfer,paste);
  }
  if (paste==='validation' || axis && paste==='all') copyRangeValidation(entries,origin,target,transfer,shiftRange);
  for (const range of merges) applyXlsxMergeCellsEdit(entries,{sheetId:destinationSheetId,range},undefined);
  if (paste!=='all') return diffXlsxPartState(before,entries);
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

export function sparseXlsxRangeCopyCells(origin:Worksheet,target:Worksheet,transfer:Transfer,associated:boolean): Address[] {
  const {source,destination} = transfer;
  const rowDelta = destination.start.row-source.start.row;
  const columnDelta = destination.start.column-source.start.column;
  const positions = new Map<string,Address>();
  const collect = (model:Worksheet,bounds:Rectangle,offsetRow:number,offsetColumn:number) => {
    const add = (cell:Address) => {
      if (!contains(bounds,cell)) return;
      const row = cell.row+offsetRow,column = cell.column+offsetColumn;
      positions.set(row+':'+column,{row,column});
    };
    for (const cell of model.cells) add(cell);
    if (!associated) return;
    for (const entry of [...model.comments,...model.reviewConversations]) add(parseXlsxCellReference(entry.reference));
    for (const sparkline of model.sparklines) add(parseXlsxCellReference(sparkline.targetCell));
    for (const link of model.hyperlinks) {
      const range:Rectangle = parseXlsxCellRangeReference(link.reference);
      if (!intersection(bounds,range)) continue;
      if (range.start.row!==range.end.row || range.start.column!==range.end.column) {
        throw new Error('整行列粘贴范围包含跨格超链接 '+link.reference+'。');
      }
      add(range.start);
    }
  };
  collect(origin,source,0,0);
  collect(target,destination,-rowDelta,-columnDelta);
  if (positions.size>1_000) throw new RangeError('原生整行列粘贴最多变更 1000 个现有单元格。');
  return [...positions.values()].sort((a,b)=>a.row-b.row || a.column-b.column);
}

function copyAxisProperties(entries:Map<string,Uint8Array>,origin:Worksheet,target:Worksheet,transfer:Transfer,paste:string): void {
  const {source,destination,destinationSheetId,axis} = transfer;
  if (axis==='column') {
    const edits = [];
    for (let column=source.start.column;column<=source.end.column;column++) {
      const next = column+destination.start.column-source.start.column;
      const original = origin.columnRanges.find((item:ColumnProperties)=>item.min<=column && column<=item.max);
      const previous = target.columnRanges.find((item:ColumnProperties)=>item.min<=next && next<=item.max);
      if (!original && !previous) continue;
      edits.push({sheetId:destinationSheetId,min:next,max:next,
        ...(paste==='column-widths' ? {} : {styleIndex:original?.styleIndex ?? null}),
        ...(paste==='formats' ? {} : {width:original?.width ?? null,customWidth:original?.customWidth ?? null,bestFit:original?.bestFit ?? null})});
    }
    if (edits.length) applyXlsxWorksheetColumnPropertiesEdits(entries,edits);
    return;
  }
  const shift = destination.start.row-source.start.row;
  const sourceRows = new Map<number,RowProperties>(origin.rows.filter((row:RowProperties)=>row.index>=source.start.row && row.index<=source.end.row)
    .map((row:RowProperties)=>[row.index+shift,row]));
  const targetRows = target.rows.filter((row:RowProperties)=>row.index>=destination.start.row && row.index<=destination.end.row);
  const edits = [...new Set([...sourceRows.keys(),...targetRows.map((row:RowProperties)=>row.index)])].map(row=>{
    const original = sourceRows.get(row);
    return {sheetId:destinationSheetId,row,styleIndex:original?.styleIndex ?? null,customFormat:original?.customFormat ?? null,
      ...(paste==='formats' ? {} : {height:original?.height ?? null,customHeight:original?.customHeight ?? null})};
  });
  if (edits.length) applyXlsxWorksheetRowPropertiesEdits(entries,edits);
}

function copyRangeValidation(entries:Map<string,Uint8Array>,origin:Worksheet,target:Worksheet,transfer:Transfer,
  shiftRange:(range:Rectangle)=>string): void {
  const {source,destination,destinationSheetId} = transfer;
  const rowDelta = destination.start.row-source.start.row;
  const columnDelta = destination.start.column-source.start.column;
  for (const rule of target.dataValidations) {
    const bounds:Rectangle[] = rule.ranges.map(parseXlsxCellRangeReference);
    if (!bounds.some(area=>intersection(destination,area))) continue;
    const remaining = bounds.flatMap(area=>subtractXlsxRectangle(area,destination));
    if (remaining.length) {
      const first = remaining[0]!.start, anchor = bounds[0]!.start;
      applyXlsxSetDataValidationEdit(entries,dataValidationEdit(rule,destinationSheetId,remaining.map(rangeText),rule.id,
        first.row-anchor.row,first.column-anchor.column),undefined);
    } else applyXlsxDeleteDataValidationEdit(entries,{sheetId:destinationSheetId,validationId:rule.id});
  }
  for (const rule of origin.dataValidations) {
    const bounds:Rectangle[] = rule.ranges.map(parseXlsxCellRangeReference);
    const clipped = bounds.map(area=>intersection(source,area)).filter((part):part is Rectangle=>Boolean(part));
    if (!clipped.length) continue;
    const first = clipped[0]!.start, anchor = bounds[0]!.start;
    applyXlsxSetDataValidationEdit(entries,dataValidationEdit(rule,destinationSheetId,clipped.map(shiftRange),null,
      first.row+rowDelta-anchor.row,first.column+columnDelta-anchor.column),undefined);
  }
}
