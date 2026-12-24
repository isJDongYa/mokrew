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
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { intersectsSheetMerge, sheetCellWritable, sheetRange, sheetAddress, type SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import { validateXlsxRichStringEdit } from '../spreadsheet/richText.js';
import { selectionRanges } from './selectionView.js';

type SpellingRun={text:string;preserveSpace?:boolean;properties?:import('../spreadsheet/spreadsheetTypes.js').XlsxRichTextRunProperties};
type CellText = { kind?: string; text?: string; runs?:readonly SpellingRun[]; phoneticRuns?: readonly unknown[]; phoneticProperties?: unknown };
type Cell = { reference:string; row:number; column:number; content?: import('../spreadsheet/calculationTypes.js').CellContent;
  formula?: unknown; formulaMembership?:unknown; metadata?:unknown };
type Annotation={cell:string;text:string;writable:boolean;runs?:SpellingRun[];noteId?:string;author?:string;commentId?:string};
type Model = {
  comments?: readonly {reference:string;id:string;author:{name:string};text:{kind:string;text:string}}[];
  reviewConversations?: readonly {reference?:string;done?:boolean;messages:readonly {id:string;text:string}[]}[]; cells:readonly Cell[]; protection?:{sheet?:boolean;objects?:boolean}; protectedRanges?:SheetProtectionRanges;
  mergedRanges?: readonly {reference:string;topLeftCell:string}[]; opaqueSource?:boolean;
  cellPresentations?: ReadonlyMap<string,{resolvedStyle?:{protection?:{locked?:boolean}}}> };
type Workbook = { worksheets:ReadonlyMap<string,Model>; sharedStrings?:readonly CellText[] };

const supportedProperties=new Set(['bold','italic','strike','condense','extend','outline','shadow','underline',
  'verticalAlignment','fontSize','color','font','family','charset','scheme']);

// Project only fields the inline-string writer can round-trip. Never expose
// the shared-string index or let a UI edit mutate its other references.
function spellingRuns(value:CellText):SpellingRun[]|undefined {
  if(!value.runs?.length)return;
  try{
    const runs=value.runs.map(({text,preserveSpace,properties})=>({
      text,...(preserveSpace?{preserveSpace:true}:{}),...(properties?{properties:structuredClone(properties)}:{}),
    }));
    if(runs.map(run=>run.text).join('')!==value.text||
      runs.some(run=>Object.keys(run.properties??{}).some(key=>!supportedProperties.has(key))))return;
    validateXlsxRichStringEdit({kind:'rich',runs});
    return runs;
  }catch{
    return;
  }
}

export function readXlsxSpelling(ast: Workbook, request: DocumentFields) {
  const id=request.sheet;
  const sheet=typeof id==='string' ? ast.worksheets.get(id) : undefined;
  if (!sheet || sheet.opaqueSource) throw new Error('The selected worksheet is unavailable');
  const ranges=selectionRanges(request.ranges);
  const after=request.after ?? 0;
  if (typeof after!=='number' || !Number.isSafeInteger(after) || after<0) throw new RangeError('Invalid worksheet spelling cursor');
  const covers=(cell:Pick<Cell,'row'|'column'>)=>ranges.some(({start,end})=>cell.row>=start.row && cell.row<=end.row
    && cell.column>=start.column && cell.column<=end.column);
  const mergeBounds=sheet.mergedRanges?.flatMap(({reference,topLeftCell})=>{
    const range=sheetRange(reference);
    return range ? [{topLeftCell,startRow:range.start.row,startColumn:range.start.column,endRow:range.end.row,endColumn:range.end.column}] : [];
  }) ?? [];
  const cells:Annotation[]=[];
  // Put annotations after the last possible grid cell. A note and a text value can share a cell.
  const annotationStart=1048576*16384;
  const inScope=(cell:string)=>{const p=sheetAddress(cell);return p && covers(p)};
  const annotate=sheet.protection?.sheet!==true || sheet.protection?.objects===false;
  const annotations:Annotation[]=[];
  if(request.annotations===true){
    for(const note of sheet.comments??[]){
      if(!inScope(note.reference)||/^tc=\{/iu.test(note.author.name))continue;
      annotations.push({cell:note.reference,author:note.author.name,noteId:note.id,text:note.text.text,writable:annotate&&note.text.kind!=='rich'});
    }
    for(const thread of sheet.reviewConversations??[])if(thread.reference && inScope(thread.reference)){
      for(const message of thread.messages) annotations.push({cell:thread.reference,commentId:message.id,text:message.text,writable:annotate&&!thread.done});
    }
  }
  let position=after;
  let textLength=0;
  for (const cell of sheet.cells) {
    const cursor=(cell.row-1)*16_384+cell.column;
    if (cursor<=after || cell.formula || cell.formulaMembership || cell.metadata || !covers(cell)) continue;
    const content=cell.content;
    const source=content?.kind==='sharedString' && content.index!==undefined ? ast.sharedStrings?.[content.index]
      : content?.kind==='inlineString' ? content.value : undefined;
    if (!source || !('text' in source) || !source.text || source.phoneticRuns?.length || source.phoneticProperties) continue;
    const runs=request.richText===true&&source.kind==='rich'?spellingRuns(source):undefined;
    if (source.kind!=='plain'&&!runs) continue;
    if (mergeBounds.some(range=>range.topLeftCell!==cell.reference && intersectsSheetMerge(range,cell.row,cell.column,cell.row,cell.column))) continue;
    const weight=source.text.length+(runs?JSON.stringify(runs).length:0);
    if (cells.length && (cells.length>=180 || textLength+weight>120_000)) return {cells,next:position};
    const writable=sheetCellWritable(sheet.protection?.sheet===true,sheet.protectedRanges??[],cell.row,cell.column,
      sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.protection?.locked!==false);
    cells.push({cell:cell.reference,text:source.text,writable,...(runs?{runs}:{})});
    textLength+=weight;
    position=cursor;
  }
  for(const [index,item] of annotations.entries()){
    const cursor=annotationStart+index+1;
    if(cursor<=after||!item.text)continue;
    if(cells.length && (cells.length>=180||textLength+item.text.length>120000))return {cells,next:position};
    cells.push(item);textLength+=item.text.length;position=cursor;
  }
  return {cells};
}
