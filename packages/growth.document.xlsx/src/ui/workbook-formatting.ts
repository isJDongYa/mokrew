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
import { readNumberPreview } from './sheet-action-results.js';
import { object as obj, records as list, stringValue as text } from '@mokrew/contracts/field-values';
import type { WorkbookContext } from './sheet-workbench.js';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { sheetRange } from '@mokrew/document/sheet-layout';
import type { SheetSelection } from './sheet-workbench.js';
import { openSheetNumberFormat } from './sheet-number-format.js';
import { openSheetCellFormat } from './sheet-cell-format.js';
import { type SheetPalette } from './sheet-format-pickers.js';
import { styleRanges } from './sheet-style-actions.js';

export function createCellFormatting(shared: WorkbookContext) {
  const { app, host, sheets } = shared;
  const local = (caption: Caption) => officeLabel(app, caption);

  function sheetPalette(selection?:SheetSelection): SheetPalette {
    return {theme:obj(shared.workbook.theme),storage:shared.storage,preview:paint=>shared.grid?.previewFormat(selection ?? shared.selection,paint)};
  }

  const cellFormatPreview = (selection: SheetSelection) => async (code: string, signal: AbortSignal) =>
    readNumberPreview((await shared.read({ view: 'number-format', sheet: selection.sheet, cell: selection.cell, code }, signal)).content);
  function editSheetNumberFormat(anchor: HTMLElement, selection: SheetSelection): void {
    openSheetNumberFormat(app, anchor, text(selection.style?.numberFormat) || 'General', cellFormatPreview(selection),
      code => shared.dispatch({ kind: 'sheet.setRangeStyle', sheetId: selection.sheet, range: selection.range, style: { numberFormat: code } }));
  }
  function editSheetCellFormat(_anchor: HTMLElement, selection: SheetSelection, tab = 'number'): void {
    const targetDocument = shared.document?.id;
    const worksheet=sheets().find(item=>item.id===selection.sheet);
    const area=sheetRange(selection.range);
    const overlaps=(ref:string)=>{
      const bounds=sheetRange(ref);
      return bounds && area && bounds.start.row<=area.end.row && area.start.row<=bounds.end.row &&
        bounds.start.column<=area.end.column && area.start.column<=bounds.end.column;
    };
    const isTable=list(worksheet?.tables).some(entry=>overlaps(text(entry.range)));
    const merge=list(worksheet?.merges).find(entry=>overlaps(text(entry.reference)));
    const reason=isTable?local(['表格内不能合并单元格','Cannot merge cells in a table']):
      (selection.ranges?.length??1)>1||!merge&&!selection.range.includes(':')?local(['请选择连续的多个单元格','Select a contiguous range']):'';
    openSheetCellFormat(app, selection, cellFormatPreview(selection), style => {
      const {mergeCells,...patch}=style;
      const command=Object.keys(patch).length?styleRanges(selection,patch):undefined;
      if (typeof mergeCells==='boolean'&&!reason) {
        const commands=command?.kind==='document.batch'?list(command.commands):command?[command]:[];
        commands.push({kind:mergeCells?'sheet.mergeCells':'sheet.unmergeCells',sheetId:selection.sheet,
          range:merge?text(merge.reference):selection.range,...(mergeCells?{discardCoveredContent:false}:{})});
        return shared.dispatch({kind:'document.batch',commands});
      }
      return command ? shared.dispatch(command) : Promise.resolve();
    }, shared.signal, () => {
      const focused = window.document.activeElement;
      if (shared.document?.id === targetDocument && shared.selection?.sheet === selection.sheet && host.getClientRects().length
          && (focused === window.document.body || host.contains(focused)) && !window.document.querySelector('dialog[open]')) {
        shared.grid?.focus();
      }
    }, tab, {merged:Boolean(merge),reason}, area && (selection.ranges?.length??1)===1 &&
      (area.end.row-area.start.row+1)*(area.end.column-area.start.column+1)<=4096
      ? async () => {
        const page=await shared.read({view:'grid',sheet:selection.sheet,rowStart:area.start.row,columnStart:area.start.column,
          rowCount:area.end.row-area.start.row+1,columnCount:area.end.column-area.start.column+1},shared.signal);
        return list(page.content.rows).flatMap(row=>list(row.cells));
      } : undefined);
  }

  return { palette: sheetPalette, cellFormat: editSheetCellFormat, numberFormat: editSheetNumberFormat };
}
