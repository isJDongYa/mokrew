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
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { applyXlsxWorksheetEdit } from './editor.js';
import { applyXlsxSetHyperlinkEdit } from './hyperlinkEditor.js';
import { applyXlsxMergeCellsEdit } from './mergedCellEditor.js';
import { applyXlsxAddImageEdit, applyXlsxAddChartEdit, xlsxChartReferenceReader } from './spreadsheetDrawingEditor.js';
import { applyXlsxRangeStyleEdit } from './styleEditor.js';
import { applyXlsxWorkbookStructureEdit } from './workbookEditor.js';
import { parseXlsxWorkbookModel } from './workbookModel.js';
import { applyXlsxWorksheetViewStateEdit } from './worksheetViewEditor.js';

type WorksheetIdentity = { id: string; name: string; kind: string };

export function applyXlsxChartDashboardEdit(entries: Map<string, Uint8Array>, edit: Record<string, unknown>): void {
  const { sheetId, range, name, chartType = 'bar' } = edit;
  if (typeof sheetId !== 'string' || typeof range !== 'string' || typeof name !== 'string') {
    throw new TypeError('Choose the dashboard source and enter a sheet name');
  }
  const bounds = sheetRange(range);
  if (!bounds || bounds.sheet || bounds.start.row === bounds.end.row || bounds.start.column === bounds.end.column) {
    throw new Error('Select a rectangle with headers, a category column and at least one numeric column');
  }
  const { start, end } = bounds;
  const width = end.column - start.column + 1;
  const height = end.row - start.row + 1;
  if (width * height > 10_000 || width > 33) throw new RangeError('A chart dashboard accepts up to 32 value columns and 10,000 source cells');
  if (chartType !== 'bar' && chartType !== 'line') throw new Error('Choose a column or line chart for the dashboard');
  const sheets = parseXlsxWorkbookModel(entries).sheets as readonly WorksheetIdentity[];
  const source = sheets.find(item => item.id === sheetId && item.kind === 'worksheet');
  if (!source) throw new Error('Dashboard source worksheet is missing');
  const sourceSheet = "'" + source.name.replaceAll("'", "''") + "'!";
  const address = (row: number, column: number) => '$' + sheetColumn(column) + '$' + row;
  const reference = (column: number) => sourceSheet + address(start.row + 1, column) + ':' + address(end.row, column);
  const categoriesFormula = reference(start.column);
  const read = xlsxChartReferenceReader(entries, sheetId);
  if (!read(categoriesFormula)) throw new Error('The source category column is empty');
  const metrics = Array.from({ length: width - 1 }, (_, index) => start.column + index + 1).flatMap(column => {
    const valuesFormula = reference(column);
    const values = read(valuesFormula);
    if (!values?.some(value => typeof value === 'number')) return [];
    const titleFormula = sourceSheet + address(start.row, column);
    const title = String(read(titleFormula)?.[0] ?? '').replace(/\s+/gu, ' ').trim().slice(0, 255).toWellFormed();
    return [{ valuesFormula, title: title || sheetColumn(column), ...(title ? { titleFormula } : {}) }];
  });
  if (!metrics.length) throw new Error('The selection has no numeric values to chart');

  const title = name.trim();
  applyXlsxWorkbookStructureEdit(entries, { kind: 'addSheet', name: title });
  const destination = (parseXlsxWorkbookModel(entries).sheets as readonly WorksheetIdentity[]).find(item => item.name === title);
  if (!destination) throw new Error('Missing XLSX chart dashboard worksheet');
  const prefix = sourceSheet + address(start.row, start.column);
  const sourceDescription = prefix + ':' + address(end.row, end.column);
  applyXlsxWorksheetEdit(entries, { kind: 'setRange', sheet: destination.id, startCell: 'B1', values: [[title], [null], [sourceDescription]] }, undefined);
  for (const range of ['B1:M2', 'B3:M3']) applyXlsxMergeCellsEdit(entries, { sheetId: destination.id, range }, undefined);
  applyXlsxRangeStyleEdit(entries, { sheetId: destination.id, range: 'B1', style: { font: {
    bold: true, size: 18, color: { kind: 'rgb', rgb: 'FF234760' },
  }, alignment: { vertical: 'center' } } });
  applyXlsxSetHyperlinkEdit(entries, { sheetId: destination.id, range: 'B3', location: prefix, display: sourceDescription });
  applyXlsxWorksheetViewStateEdit(entries, { sheetId: destination.id, workbookViewId: 0, showGridLines: false });
  for (const [index, metric] of metrics.entries()) {
    const row = 5 + 13 * Math.floor(index / 2);
    const column = 2 + 6 * (index % 2);
    const anchor = { kind: 'twoCell' as const, from: { row, column, columnOffset: 6 }, to: { row: row + 12, column: column + 6 } };
    const { titleFormula, ...series } = metric;
    applyXlsxAddChartEdit(entries, { ...series, sheetId: destination.id, name: series.title, chartType, categoriesFormula, anchor }, titleFormula);
  }
  if(edit.snapshot!==undefined){
    const row=6+13*Math.ceil(metrics.length/2);
    applyXlsxAddImageEdit(entries,{sheetId:destination.id,name:title+' · PNG',alt:sourceDescription,
      dataBase64:edit.snapshot,mimeType:'image/png',anchor:{kind:'oneCell',from:{row,column:2,rowOffset:0,columnOffset:0},
        width:360*Math.min(2,metrics.length),height:202.5*Math.ceil(metrics.length/2)}});
  }
}
