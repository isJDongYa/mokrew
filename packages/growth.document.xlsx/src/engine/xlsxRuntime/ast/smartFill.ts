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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import {isList} from '../spreadsheet/array.js';
import type { DocumentFields } from '@mokrew/contracts/document-engine';
import { cellOffset, rowOffset } from './gridIndex.js';
import { formattedXlsxValue } from './agentView.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { sheetAddress, sheetCellWritable, sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';

type GridCell = { column: number; value?: unknown; occupied?: boolean; formula?: string };
type Pattern = (inputs: readonly string[]) => string | undefined;
type CandidateRow = { row: number; inputs: string[]; example?: string };
const transformations = [
  (value: string) => value.trim(),
  (value: string) => value.trim().toLocaleUpperCase(),
  (value: string) => value.trim().toLocaleLowerCase(),
];
const separators = [/\s+/u, /-/u, /_/u, /\//u, /,/u, /@/u, /[()]/u, /\./u];
function empty(status: string) { return { status, proposals: [] } }

function previewXlsxSmartFill(byIndex: ReadonlyMap<number, { cells: readonly GridCell[] }>,
  usable: (row: number, column: number) => boolean, range: NonNullable<ReturnType<typeof sheetRange>>, suggestFirst:boolean) {
  const column = range.start.column;
  const columns = Math.min(3,column-1);
  const rows: CandidateRow[] = [];
  for (let row = range.start.row; row <= range.end.row; row++) {
    const existing = byIndex.get(row)?.cells ?? [];
    const inputs = Array.from({ length: columns },(_,index) => String(existing
      .find(cell => cell.column === column-columns+index)?.value ?? '').slice(0,4_096));
    const target = existing.find(cell => cell.column === column);
    if (!inputs.some(Boolean) || target?.formula) continue;
    const example = target?.occupied || target?.value !== undefined && target.value !== ''
      ? String(target.value ?? '') : undefined;
    if (example || example === undefined && usable(row,column)) rows.push({row,inputs,...optionalField('example', example)});
  }
  const examples = rows.filter((row): row is CandidateRow & { example: string } => row.example !== undefined);
  const blanks = rows.filter(row => row.example === undefined);
  if (!examples.length) return empty('examples');
  if (!blanks.length) return empty('blank');
  const fragments: Pattern[] = [];
  const wholeCells: Pattern[][] = [];
  for (let index = 0; index < columns; index++) {
    const full = transformations.map(transform => (inputs: readonly string[]) => transform(itemAt(inputs, index)));
    wholeCells.push(full);
    fragments.push(...full);
    for (const separator of separators) {
      for (const transform of transformations) {
        const parts = (inputs: readonly string[]) => transform(itemAt(inputs, index)).split(separator).map(value => value.trim());
        fragments.push(inputs => { const values = parts(inputs); return values.length > 1 ? values[0] : undefined });
        fragments.push(inputs => { const values = parts(inputs); return values.length > 1 ? values.at(-1) : undefined });
      }
    }
  }
  const first = itemAt(examples, 0);
  for (const [index,family] of wholeCells.entries()) {
    for (const left of family) for (const [second,alternate] of wholeCells.entries()) {
      if (index === second) continue;
      for (const right of alternate) {
        const a = left(first.inputs), b = right(first.inputs);
        if (!a || !b || a.length+b.length > first.example.length || !first.example.startsWith(a) || !first.example.endsWith(b)) continue;
        const between = first.example.slice(a.length,first.example.length-b.length);
        if (between.length > 12) continue;
        fragments.push(inputs => {
          const first = left(inputs), last = right(inputs);
          return first && last ? first+between+last : undefined;
        });
      }
    }
  }
  let best: string[] | undefined;
  for (const candidate of fragments) {
    if (!examples.every(({inputs,example})=>candidate(inputs) === example)) continue;
    const predicted = blanks.map(({inputs})=>candidate(inputs));
    if (!predicted.every((value): value is string => typeof value === 'string' && value.length > 0)) continue;
    const previous=best;
    if (previous && predicted.some((value,index)=>value !== previous[index])) {
      // A repeated word in the example can match either end. Only offer
      // the leading word when it explains every example and prediction.
      const leading=(row:CandidateRow)=>row.inputs.at(-1)?.trim().split(/\s+/u)[0]??'';
      if(suggestFirst && examples.every(row=>row.example===leading(row)) &&
          blanks.every((row,i)=>previous[i]===leading(row)||predicted[i]===leading(row))) {
        return {status:'suggested',examples:examples.length,
          proposals:blanks.map(row=>({cell:sheetColumn(column)+row.row,value:leading(row)}))};
      }
      return empty('ambiguous');
    }
    best = predicted;
  }
  if (!best) return empty('pattern');
  return { status: 'ready', examples: examples.length,
    proposals: blanks.map(({row},index)=>({ cell:sheetColumn(column)+row, value:best[index] })) };
}

// Preview and acceptance share the same bounded AST read. A previously
// suggested target that is occupied now must not become a new example.
export function planXlsxSmartFill(ast:Omit<import('./agentView.js').XlsxReadAst,'kind'>,request:DocumentFields,
  locator:(sheetId:string,cell:string)=>string) {
  const area=typeof request.range==='string'?sheetRange(request.range):undefined;
  const id=request.sheet;
  if (typeof id!=='string' || !area || area.sheet || area.start.column!==area.end.column || area.start.column<2 ||
      area.end.row<=area.start.row || area.end.row-area.start.row>=1_000) return empty('selection');
  const sheet=ast.worksheets.get(id);
  if (!sheet || sheet.opaqueSource) throw new Error('找不到可读取的工作表。');
  const accepted=new Map<string,string>();
  const column=area.start.column;
  if (request.accepted!==undefined) {
    if (!isList(request.accepted) || request.accepted.length>1_000) throw new TypeError('Invalid smart fill acceptance');
    for (const item of request.accepted) {
      if (!item || typeof item!=='object' || !('cell' in item) || typeof item.cell!=='string' || !('value' in item))
        throw new TypeError('Invalid smart fill proposal');
      const point=sheetAddress(item.cell);
      if (!point || point.column!==column || point.row<area.start.row || point.row>area.end.row ||
          item.cell!==sheetColumn(column)+point.row || accepted.has(item.cell) ||
          typeof item.value!=='string' || !item.value || item.value.length>32767) throw new TypeError('Invalid smart fill proposal');
      accepted.set(item.cell,item.value);
    }
    if (!accepted.size) return empty('cancelled');
  }
  const rows=new Map<number,{cells:GridCell[]}>();
  const col=sheet.columnRanges?.findLast(span=>span.min<=column && span.max>=column);
  const unavailable=new Map<string,string>();
  const part=ast.workbook.sheets.find(item=>item.id===id)?.partPath;
  const bounds=[...(sheet.mergedRanges??[]).map(m=>m.reference),
    ...(ast.workbook.advancedData?.pivotTables??[]).filter(report=>report.sourcePart===part)
      .map(report=>report.location?.reference)].flatMap(ref=>{
    const range=ref && sheetRange(ref);
    return range && range.start.column<=column && column<=range.end.column ? [range] : [];
  });
  for (let row=area.start.row;row<=area.end.row;row++) {
    const ref=sheetColumn(column)+row;
    const cells:GridCell[]=[];
    const entry=sheet.rows[rowOffset(sheet.rows,row)];
    const axis=entry?.index===row?entry:undefined;
    if (axis?.hidden || axis?.height===0 || col?.hidden || col?.width===0 || sheet.pages?.hidden(row) ||
        bounds.some(range=>range.start.row<=row && row<=range.end.row)) {
      unavailable.set(ref,'excluded');
      continue;
    }
    const first=cellOffset(sheet.cells,{row,column:Math.max(1,column-3)});
    for (let i=first;i<sheet.cells.length;i++) {
      const cell=itemAt(sheet.cells, i);
      if (cell.row!==row || cell.column>column) break;
      const formula=!!(cell.formula || cell.formulaMembership);
      const occupied=!!(formula || 'metadata' in cell && cell.metadata || cell.cellMetadataIndex!==undefined || cell.valueMetadataIndex!==undefined ||
        cell.content && cell.content.kind!=='blank');
      if (cell.column===column && occupied && accepted.has(ref)) {
        unavailable.set(ref,'occupied');
        break;
      }
      cells.push({column:cell.column,occupied,...optionalField('formula', formula?'=':undefined),value:formattedXlsxValue(ast,sheet,cell)});
    }
    if (!unavailable.has(ref)) rows.set(row,{cells});
  }
  const mayWrite=(row:number,column:number)=>{
    if (!sheet.protection?.sheet) return true;
    const ref=sheetColumn(column)+row;
    const entry=sheet.rows[rowOffset(sheet.rows,row)];
    const inherited=entry?.index===row && entry.customFormat ? entry.styleIndex : undefined;
    const style=sheet.cellPresentations?.get(ref)?.resolvedStyle ??
      resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,inherited??col?.styleIndex??0);
    const allowed=sheetCellWritable(true,sheet.protectedRanges??[],row,column,style.protection?.locked!==false);
    if (!allowed) unavailable.set(ref,'protected');
    return allowed;
  };
  const current=previewXlsxSmartFill(rows,mayWrite,area,request.suggestFirst===true);
  if (request.accepted===undefined) return current;
  const proposals=current.proposals.filter(p=>accepted.get(p.cell)===p.value);
  const selected=new Set(proposals.map(p=>p.cell));
  const skipped=[...accepted.keys()].filter(cell=>!selected.has(cell)).map(cell=>({cell,reason:unavailable.get(cell)??'changed'}));
  return {status:proposals.length?'ready':'skipped',proposals,skipped,...(proposals.length && {command:{
    kind:'document.batch',
    preconditions:proposals.map(({cell})=>({sheetId:id,cell,locator:locator(id,cell)})),
    commands:proposals.map(({cell,value})=>({kind:'sheet.setCell',sheet:id,cell,value})),
  }})};
}
