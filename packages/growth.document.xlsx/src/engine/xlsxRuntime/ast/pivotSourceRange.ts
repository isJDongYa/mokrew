import { sheetRange } from '@mokrew/document/sheet-layout';
import { chartSourceRange } from '../spreadsheet/chartSourceRange.js';
import type { PivotDynamicSource } from '../spreadsheet/pivotDynamicSource.js';
import { formatXlsxCellReference } from '../spreadsheet/cellReference.js';
import type { XlsxReadAst } from './agentView.js';
import { cellAt } from './gridIndex.js';

type Base = {kind?:unknown;relationshipId?:unknown;connectionId?:unknown;sheetName?:unknown; reference?:unknown; definedName?:unknown};
type Cache = {source:Base;dynamicSource?:PivotDynamicSource};

// Resolve references only. A cache declaration cannot invoke arbitrary
// formulas or fetch remote workbooks. Never read a stale fallback range
// when the declared source cannot be evaluated locally.
export function effectivePivotSource(ast:XlsxReadAst,cache:Cache) {
  const {source,dynamicSource:input}=cache;
  if(!input||input.kind==='empty')return source;
  const sheets=[...ast.worksheets.values()];
  const named=(name:unknown)=>typeof name==='string'&&sheets.find(s=>s.name.toLowerCase()===name.toLowerCase());
  const owner=named(source.sheetName);
  const formula=input.kind==='anchor'?input.ref:input.formula.trim().replace(/^=/u,'');
  const anchor=/^(?:_xlfn\.)?ANCHORARRAY\((.+)\)$/iu.exec(formula);
  const spill=input.kind==='anchor'||!!anchor||formula.endsWith('#');
  const target=anchor?anchor[1]!:formula.replace(/#$/u,'');
  const range=chartSourceRange(ast.workbook,owner?owner.id:'',target);
  if(!range)return;
  const sheet=range.sheet===undefined?owner:named(range.sheet);
  if(!sheet||sheet.opaqueSource||sheet.pages)return;
  let area=range;
  if(spill){
    if(range.start.row!==range.end.row||range.start.column!==range.end.column)return;
    const cell=cellAt(sheet.cells,range.start);
    if(cell?.formula?.kind!=='dynamicArray'||!cell.formula.dynamicMetadata||!cell.formula.range||
        cell.content?.kind==='error')return;
    const block=sheetRange(cell.formula.range.reference);
    if(!block||block.start.row!==range.start.row||block.start.column!==range.start.column)return;
    area=block;
  }
  const reference=formatXlsxCellReference(area.start)+':'+formatXlsxCellReference(area.end);
  return {...source,sheetName:sheet.name,reference,definedName:undefined};
}
