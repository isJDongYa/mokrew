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
import { itemAt } from '@mokrew/contracts/field-values';
import { sheetRange } from '@mokrew/document/sheet-layout';
import { chartSourceRange } from '../spreadsheet/chartSourceRange.js';
import type { PivotDynamicSource } from '../spreadsheet/pivotDynamicSource.js';
import { formatXlsxCellReference } from '../spreadsheet/cellReference.js';
import type { XlsxReadAst } from './agentView.js';
import { cellAt } from './gridIndex.js';

type Base=import('../spreadsheet/advancedData.js').PivotCache['source'];
type Cache = {source:Base;dynamicSource?:PivotDynamicSource};

// Resolve references only. A cache declaration cannot invoke arbitrary
// formulas or fetch remote workbooks. Never read a stale fallback range
// when the declared source cannot be evaluated locally.
export function effectivePivotSource(ast:XlsxReadAst,cache:Cache) {
  const {source,dynamicSource:input}=cache;
  if((!input||input.kind==='empty')&&source.kind==='worksheet'&&typeof source.definedName==='string'
      &&!source.reference&&!source.relationshipId&&!source.connectionId) {
    const name=source.definedName.toLowerCase();
    const matches=[...ast.worksheets.values()].flatMap(sheet=>
      (sheet.tables??[]).filter(t=>typeof t.name==='string'&&t.name.toLowerCase()===name).map(table=>({sheet,table})));
    if(matches.length!==1)return source;
    const {sheet,table}=itemAt(matches, 0);
    if(sheet.opaqueSource||sheet.pages||table.headerRowCount!==1||source.sheetName&&source.sheetName!==sheet.name)return source;
    const range=typeof table.range==='string'&&sheetRange(table.range);
    const totals=Number(table.totalsRowCount??0);
    if(!range||!Number.isSafeInteger(totals)||totals<0||range.end.row-totals<=range.start.row)return source;
    const end={...range.end,row:range.end.row-totals};
    return {...source,sheetName:sheet.name,reference:formatXlsxCellReference(range.start)+':'+formatXlsxCellReference(end)};
  }
  if(!input||input.kind==='empty')return source;
  const sheets=[...ast.worksheets.values()];
  const named=(name:unknown)=>typeof name==='string'&&sheets.find(s=>s.name.toLowerCase()===name.toLowerCase());
  const owner=named(source.sheetName);
  const formula=input.kind==='anchor'?input.ref:input.formula.trim().replace(/^=/u,'');
  const anchor=/^(?:_xlfn\.)?ANCHORARRAY\((.+)\)$/iu.exec(formula);
  const spill=input.kind==='anchor'||!!anchor||formula.endsWith('#');
  const target=anchor?itemAt(anchor,1):formula.replace(/#$/u,'');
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
  const {definedName: _definedName, ...resolved} = source;
  return {...resolved,sheetName:sheet.name,reference};
}
