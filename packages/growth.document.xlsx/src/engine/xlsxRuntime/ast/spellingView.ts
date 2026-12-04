import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { intersectsSheetMerge, sheetCellWritable, sheetRange, type SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import { selectionRanges } from './selectionView.js';

type PlainText = { kind?: string; text?: string; phoneticRuns?: readonly unknown[]; phoneticProperties?: unknown };
type Cell = { reference:string; row:number; column:number; content?: { kind:string; index?:number; value?:unknown };
  formula?: unknown; formulaMembership?:unknown; metadata?:unknown };
type Model = { cells:readonly Cell[]; protection?:DocumentFields; protectedRanges?:SheetProtectionRanges;
  mergedRanges?: {reference:string;topLeftCell:string}[]; opaqueSource?:boolean;
  cellPresentations?: ReadonlyMap<string,{resolvedStyle?:{protection?:{locked?:boolean}}}> };
type Workbook = { worksheets:ReadonlyMap<string,Model>; sharedStrings?:readonly PlainText[] };

export function readXlsxSpelling(ast: Workbook, request: DocumentFields) {
  const id=request.sheet;
  const sheet=typeof id==='string' ? ast.worksheets.get(id) : undefined;
  if (!sheet || sheet.opaqueSource) throw new Error('The selected worksheet is unavailable');
  const ranges=selectionRanges(request.ranges);
  const after=request.after ?? 0;
  if (typeof after!=='number' || !Number.isSafeInteger(after) || after<0) throw new RangeError('Invalid worksheet spelling cursor');
  const covers=(cell:Cell)=>ranges.some(({start,end})=>cell.row>=start.row && cell.row<=end.row
    && cell.column>=start.column && cell.column<=end.column);
  const mergeBounds=sheet.mergedRanges?.flatMap(({reference,topLeftCell})=>{
    const range=sheetRange(reference);
    return range ? [{topLeftCell,startRow:range.start.row,startColumn:range.start.column,endRow:range.end.row,endColumn:range.end.column}] : [];
  }) ?? [];
  const cells:{cell:string;text:string;writable:boolean}[]=[];
  let position=after;
  let textLength=0;
  for (const cell of sheet.cells) {
    const cursor=(cell.row-1)*16_384+cell.column;
    if (cursor<=after || cell.formula || cell.formulaMembership || cell.metadata || !covers(cell)) continue;
    const content=cell.content;
    const source=content?.kind==='sharedString' && content.index!==undefined ? ast.sharedStrings?.[content.index]
      : content?.kind==='inlineString' ? content.value as PlainText : undefined;
    if (source?.kind!=='plain' || !source.text || source.phoneticRuns?.length || source.phoneticProperties) continue;
    if (mergeBounds.some(range=>range.topLeftCell!==cell.reference && intersectsSheetMerge(range,cell.row,cell.column,cell.row,cell.column))) continue;
    if (cells.length>=180 || textLength+source.text.length>120_000) return {cells,next:position};
    const writable=sheetCellWritable(sheet.protection?.sheet===true,sheet.protectedRanges??[],cell.row,cell.column,
      sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.protection?.locked!==false);
    cells.push({cell:cell.reference,text:source.text,writable});
    textLength+=source.text.length;
    position=cursor;
  }
  return {cells};
}
