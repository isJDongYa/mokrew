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
import type { SpreadsheetSnapshot, BoundWorksheet, PreviewSheet, ToolCell, XlsxWorksheetFormatModel,
  XlsxWorksheetRowModel } from '../spreadsheet/spreadsheetTypes.js';

type PageRequest = {sheetId:string;rowStart:number;columnStart:number;rowCount:number;columnCount:number;
  maxPageCells?:number;signal?:AbortSignal};
type PageCell = {reference:string;row:number;column:number;value:string|number|boolean;formula?:string;styleIndex?:number;
  calculationIssue?:ReturnType<typeof calculationStatus>['calculationIssue']};
type RowLayout = NonNullable<PreviewSheet['layout']>['rows'][number];

import { missingArrayProblem } from '../spreadsheet/missingArray.js';
import { calculationStatus } from '../ast/agentView.js';
import { authorizedPreviewCell,formulaRestricted } from '../ast/protectionView.js';
import { cellOffset } from '../ast/gridIndex.js';
import { assertXlsxWorkbookAst, freezeXlsxTree } from '../ast/workbookAst.js';
import { normalizePartPath } from '@mokrew/document/opc/projection/pathUtils';
import { projectXlsxNumberFormatRows } from '../ast/numberFormatView.js';
import { projectXlsxConditionalRows } from '../ast/conditionalView.js';
import { projectXlsxMerges } from '../ast/mergedRanges.js';

export function projectXlsxWorkbookAst(ast: SpreadsheetSnapshot, filePath: string, resourceUrlBuilder = defaultResourceUrl) {
  assertXlsxWorkbookAst(ast);
  const missing = missingArrayProblem(ast);
  const workbook = Object.freeze({
    ...ast.preview.workbook,
    namedStyles: ast.textResources?.styles.namedStyles,
    sheets: Object.freeze(ast.workbook.sheets.map(sheet => {
      const previewSheet = ast.preview.workbook.sheets.find(({ id }: { id: string }) => id === sheet.id);
      if (!previewSheet) return sheet;
      const worksheet = ast.worksheets.get(sheet.id);
      if (!worksheet) return freezeXlsxTree({
        ...previewSheet, name: sheet.name, position: sheet.position, state: sheet.state,
      });
      const rowLayouts = new Map<number,RowLayout>((worksheet.opaqueSource ? previewSheet.layout?.rows ?? [] : []).map(row => [row.row, row]));
      for (const row of worksheet.rows) rowLayouts.set(row.index, projectWorksheetRowLayout(row, worksheet.format));
      const showDataTypeIcons = worksheet.views?.[0]?.showDataTypeIcons ?? previewSheet.showDataTypeIcons ?? true;
      const merges = worksheet.mergedRanges ? projectXlsxMerges([...worksheet.mergedRanges]) : previewSheet.merges ?? [];
      const mergeByStart = new Map<string,NonNullable<PreviewSheet["merges"]>[number]>(merges.map(merge => [merge.startRow + ':' + merge.startColumn, merge]));
      return freezeXlsxTree({
        ...previewSheet,
        name: sheet.name,
        position: sheet.position,
        state: sheet.state,
        showDataTypeIcons,
        merges,
        rows: projectPreviewRows(projectXlsxConditionalRows(ast, worksheet,
          projectXlsxNumberFormatRows(ast, worksheet, previewSheet.rows.map(row=>({...row,cells:[...row.cells]})))), showDataTypeIcons, mergeByStart,worksheet),
        conditionalFormattingRules: worksheet.conditionalFormattingRules,
        properties: worksheet.properties,
        autoFilter: worksheet.autoFilter,
        dataValidations: worksheet.dataValidations,
        dataValidationCollections: worksheet.dataValidationCollections,
        views: worksheet.views,
        layout: {
          ...(previewSheet.layout ?? {}),
          defaultRowHeight: worksheet.format?.defaultRowHeight
            ?? previewSheet.layout?.defaultRowHeight ?? 15,
          defaultColumnWidth: worksheet.format?.defaultColumnWidth,
          baseColumnWidth: worksheet.format?.baseColumnWidth ?? 8,
          columnDigitWidth: ast.columnDigitWidth,
          rows: Object.freeze([...rowLayouts.values()].sort((left, right) => left.row - right.row)),
          columns: worksheet.columnRanges,
        },
      });
    })),
  });
  return {
    ...ast.preview,
    ...(missing ? {warnings:[...(ast.preview.warnings ?? []),missing.message]} : {}),
    workbook,
    path: filePath,
    title: filePath.split(/[\\/]/u).at(-1) ?? filePath,
    resources: Object.fromEntries(Object.entries(ast.preview.resources).map(([resourceId, resource]) => [
      resourceId,
      { ...resource, url: resourceUrlBuilder(filePath, resource.path) },
    ])),
  };
}

export function readXlsxWorkbookAstPage(ast: SpreadsheetSnapshot, request: PageRequest) {
  assertXlsxWorkbookAst(ast);
  const rowStart = boundedPositiveInteger(request.rowStart, 'rowStart', 1_048_576);
  const columnStart = boundedPositiveInteger(request.columnStart, 'columnStart', 16_384);
  const rowCount = boundedPositiveInteger(request.rowCount, 'rowCount', 1_048_576);
  const columnCount = boundedPositiveInteger(request.columnCount, 'columnCount', 16_384);
  const maxPageCells = request.maxPageCells ?? 100_000;
  if (!Number.isSafeInteger(maxPageCells) || maxPageCells < 1 || rowCount * columnCount > maxPageCells) {
    throw new RangeError('XLSX page cell budget exceeded');
  }
  if (request.signal?.aborted) {
    const error = new Error('XLSX page read was aborted');
    error.name = 'AbortError';
    throw error;
  }
  const sheet = ast.workbook.sheets.find(({ id }: { id: string }) => id === request.sheetId);
  const worksheet = ast.worksheets.get(request.sheetId);
  if (!sheet || !worksheet) throw new Error(`XLSX worksheet was not found: ${request.sheetId}`);
  const rowEnd = Math.min(1_048_576, rowStart + rowCount - 1);
  const columnEnd = Math.min(16_384, columnStart + columnCount - 1);
  if (worksheet.opaqueSource) throw Object.assign(new Error('Unable to read worksheet ' + worksheet.partPath),
    {code:'XLSX_OPAQUE_SHEET',partPath:worksheet.partPath});
  const missing = missingArrayProblem(ast);
  const selected: Array<typeof worksheet.cells[number]> = [];
  for (let at=cellOffset(worksheet.cells,{row:rowStart,column:columnStart}); at<worksheet.cells.length;) {
    if ((at & 255) === 0) request.signal?.throwIfAborted();
    const cell=worksheet.cells[at++];
    if (!cell || cell.row > rowEnd) break;
    if (cell.column >= columnStart && cell.column <= columnEnd) selected.push(cell);
    if (cell.column > columnEnd && worksheet.cells[at]?.row === cell.row)
      at = cellOffset(worksheet.cells,{row:cell.row+1,column:columnStart});
  }
  const byRow = new Map<number,PageCell[]>();
  for (const item of selected) {
    const cells = byRow.get(item.row) ?? [];
    const issue = missing && !formulaRestricted(worksheet,item.reference)
      ? calculationStatus(ast,worksheet,item).calculationIssue : undefined;
    cells.push(Object.freeze({
      reference: item.reference,
      row: item.row,
      column: item.column,
      value: cellValue(item, ast.sharedStrings),
      ...(issue ? {calculationIssue:issue} : {}),
      ...(item.formula && !formulaRestricted(worksheet,item.reference) ? { formula: item.formula.text ?? '' } : {}),
      ...(item.styleIndex !== undefined ? { styleIndex: item.styleIndex } : {}),
    }));
    byRow.set(item.row, cells);
  }
  return Object.freeze({
    sheet: Object.freeze({ id: sheet.id, sheetId: sheet.sheetId, name: sheet.name, partPath: sheet.partPath }),
    window: Object.freeze({ rowStart, rowCount, columnStart, columnCount }),
    rows: Object.freeze([...byRow.entries()].sort(([left], [right]) => left - right).map(([index, cells]) => Object.freeze({
      index, cells: Object.freeze(cells.sort((left,right) => left.column - right.column)),
    }))),
    totalMaterializedCells: worksheet.cells.length,
    returnedCells: selected.length,
    sparse: true,
  });
}

function projectWorksheetRowLayout(row: Pick<XlsxWorksheetRowModel,"index"> & Partial<XlsxWorksheetRowModel>, format?: XlsxWorksheetFormatModel) {
  return {
    row: row.index,
    height: row.height ?? format?.defaultRowHeight ?? 15,
    hidden: row.hidden ?? false,
    outlineLevel: row.outlineLevel ?? 0,
    collapsed: row.collapsed ?? false,
    ...(row.styleIndex === undefined ? {} : { styleIndex: row.styleIndex }),
  };
}

function projectPreviewRows(rows: ReturnType<typeof projectXlsxConditionalRows>, showDataTypeIcons: boolean,
  mergeByStart: ReadonlyMap<string,NonNullable<PreviewSheet['merges']>[number]>, worksheet: BoundWorksheet) {
  return rows.map(row => ({
    ...row,
    cells: row.cells.map(cell => {
      const { rowSpan, colSpan, ...rest } = cell;
      const base: typeof rest & {rowSpan?:number;colSpan?:number} = rest;
      const merge = mergeByStart.get(cell.row + ':' + cell.column);
      if (merge) {
        base.rowSpan = merge.endRow - merge.startRow + 1;
        base.colSpan = merge.endColumn - merge.startColumn + 1;
      }
      if (cell.dataType?.icon) {
        base.dataType = { ...cell.dataType, icon: { ...cell.dataType.icon, visible: showDataTypeIcons } };
      }
      return authorizedPreviewCell(worksheet,base);
    }),
  }));
}

function cellValue(cell: ToolCell & {value?:string|number|boolean}, sharedStrings: SpreadsheetSnapshot['sharedStrings']) {
  const content = cell.content;
  if (content?.kind === 'date') return content.iso;
  if (content?.kind === 'error') return content.code;
  if (content?.kind==='number'||content?.kind==='boolean'||content?.kind==='formulaString') return content.value;
  if (content?.kind === 'inlineString') return content.value?.text ?? '';
  if (content?.kind === 'sharedString') return sharedStrings[content.index]?.text ?? '';
  return cell.value ?? '';
}

function boundedPositiveInteger(value: number, field: string, maximum: number) {
  if (!Number.isSafeInteger(value) || value < 1 || value > maximum) {
    throw new RangeError(`XLSX page ${field} must be between 1 and ${maximum}`);
  }
  return value;
}

function defaultResourceUrl(sourceFilePath: string, partPath: string): string {
  const normalized = normalizePartPath(partPath) ?? partPath;
  return `/api/workbench/office/resource?path=${encodeURIComponent(sourceFilePath)}&part=${encodeURIComponent(normalized)}`;
}
