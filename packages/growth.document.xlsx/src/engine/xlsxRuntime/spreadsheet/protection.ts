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
import { isList } from './array.js';
import { sheetCellWritable } from '@mokrew/document/sheet-layout';
import type { SheetProtectionRanges } from '@mokrew/document/sheet-layout';
import { parseXlsxCellReference, parseXlsxCellRangeReference, formatXlsxCellReference } from '@mokrew/document/xlsx/cell-reference';
import { xlsxRangeMoveBounds } from './rangeMove.js';
import { parseXlsxStylesModel, resolveXlsxCellFormat } from './styles.js';

const structureCommands = new Set(['workbook.addSheet', 'workbook.createChartDashboard', 'workbook.importDelimitedSheet', 'workbook.importWorksheet', 'workbook.renameSheet', 'workbook.copySheet', 'workbook.copyWorksheetFrom',
  'workbook.moveSheet', 'workbook.setSheetState', 'workbook.deleteSheet', 'sheet.setTabColor', 'sheet.moveChartToSheet']);
const protectedViewCommands = new Set(['sheet.setViewState', 'sheet.setPrintSettings', 'sheet.recalculate', 'sheet.setCellWatches']);
// Only drawing-layer operations belong here. In-cell images, linked control
// values, chart-sheet moves and other compound writes have their own guards.
const objectEdits = [
  'addImage','addShape','addCamera','addTextBox','addWordArt','addFileAttachment','groupDrawings',
  'setDrawingAnchor','setDrawingCrop','setDrawingAlternativeText','setDrawingRotation','setDrawingAppearance',
  'setShapeText','replaceDrawingImage','deleteDrawing',
  'addChart','copyChart','updateChartSeries','setChartType','setChartCategoryAxis','setChartAxisScale',
  'setChartTrendline','setChartSecondaryAxis','setChartLegend','setChartTitle','setChartDisplay','setChartSource',
  'setChartElements','setChartAppearance','setChartSelection','setChartDataLabels','setChartErrorBars',
  'setComment','setCommentLayout','deleteComment','addThreadedComment','deleteThreadedComment',
  'setThreadedCommentText','setThreadedCommentDone',
  'addFormControl','addFormCheckbox','deleteFormControl','setFormControlProperties','setFormControlLink',
  'setFormControlValue','setFormCheckboxState',
];
type SheetProtection = Partial<import('./spreadsheetTypes.js').XlsxWorksheetProtectionModel>;
const permissionFields = new Map<string,keyof SheetProtection>([
  ['sheet.setRangeStyle', 'formatCells'], ['sheet.setAutoFilterColumn', 'autoFilter'], ['sheet.setSortState', 'sort'], ['sheet.sortRange', 'sort'],
  ['sheet.setColumnProperties', 'formatColumns'], ['sheet.setRowProperties', 'formatRows'],
  ['sheet.autoFitColumns','formatColumns'], ['sheet.autoFitRows','formatRows'],
  ['sheet.insertRows','insertRows'], ['sheet.deleteRows','deleteRows'],
  ['sheet.insertColumns','insertColumns'], ['sheet.deleteColumns','deleteColumns'],
  ['sheet.setHyperlink','insertHyperlinks'],
  ['sheet.createPivotTable','pivotTables'], ['sheet.setPivotOptions','pivotTables'],
  ['sheet.revisePivotFields','pivotTables'], ['sheet.refreshPivotCache','pivotTables'],
  ['sheet.setPivotGroupCollapsed','pivotTables'], ['sheet.filterPivotField','pivotTables'],
  ['sheet.setPivotCalculation','pivotTables'],
  ...objectEdits.map(name=>['sheet.'+name,'objects'] as const),
]);
export const nativeProtectionEdits = new Set(['workbook.setSecurity', 'sheet.setProtection', 'sheet.setProtectedRanges']);

export const changesWorkbookStructure=(kind:string)=>structureCommands.has(kind);

// Preflight only reports a definite denial. Multi-cell writes, transfers,
// style payloads and unlocking still require validation of the full command.
export function protectedSheetCommand(protection:SheetProtection|undefined,kind:string){
  if(!protection?.sheet||!kind.startsWith('sheet.')||kind==='sheet.setTabColor'||protectedViewCommands.has(kind))return false;
  if(['sheet.setCell','sheet.setTypedCell','sheet.setCellCheckbox','sheet.setRange','sheet.setProtection','sheet.moveCell','sheet.copyCell',
      'sheet.moveRange','sheet.copyRange','sheet.setOutline'].includes(kind))return false;
  const field=permissionFields.get(kind);
  return !field || protection[field]!==false;
}

type Worksheet = { name: string; protection?: SheetProtection; protectedRanges?: SheetProtectionRanges;
  autoFilter?: {reference?:string};
  tables?: readonly {id:string;filter?:{reference?:string}}[];
  cellPresentations?: ReadonlyMap<string, { resolvedStyle: { protection: { locked: boolean } } }>;
  rows: readonly { index: number; customFormat?: boolean; styleIndex?: number }[];
  columnRanges?: readonly { min: number; max: number; styleIndex?: number }[] };
type ProtectionAst = { workbook: { security: { protection: { lockStructure?: boolean; lockWindows?: boolean;
  lockRevision?: boolean; workbookVerifier?: unknown; revisionsVerifier?: unknown } } }; worksheets: ReadonlyMap<string, Worksheet> };

export function assertWorkbookProtection(ast: ProtectionAst, entries: ReadonlyMap<string, Uint8Array>, command: Record<string, unknown>, unlock = false): void {
  const kind = command.kind;
  if (typeof kind !== 'string') return;
  const workbook = ast.workbook.security.protection;
  if (workbook.lockStructure && changesWorkbookStructure(kind)) throw new Error('工作簿结构受保护，无法更改工作表。');
  if (kind === 'workbook.setSecurity') {
    if (unlock && command.lockStructure === false && command.lockWindows === undefined
      && command.lockRevision === undefined && command.revisionsVerifier === undefined
      && (workbook.lockWindows ? command.workbookVerifier === undefined : command.workbookVerifier === null)) return;
    if ((workbook.lockStructure || workbook.lockWindows) && workbook.workbookVerifier
      && (command.lockStructure === false || command.lockWindows === false || command.workbookVerifier !== undefined)) {
      throw new Error('工作簿结构由密码验证保护，无法用此命令解除。');
    }
    if (workbook.lockRevision && workbook.revisionsVerifier && (command.lockRevision === false || command.revisionsVerifier !== undefined)) {
      throw new Error('工作簿修订由密码验证保护，无法用此命令解除。');
    }
    return;
  }
  if (kind === 'sheet.moveRange' || kind === 'sheet.copyRange') {
    const { sourceSheetId, destinationSheetId, source, destination, height, width, axis } = xlsxRangeMoveBounds(command);
    const writes = kind === 'sheet.moveRange' ? [[sourceSheetId, source], [destinationSheetId, destination]] as const
      : [[destinationSheetId, destination]] as const;
    for (const [id, bounds] of writes) {
      const protection = ast.worksheets.get(id)?.protection;
      if (!protection?.sheet) continue;
      if (axis) throw new Error(`工作表受保护，无法粘贴整${axis==='row' ? '行' : '列'}。请选择明确的单元格范围。`);
      if (protection.formatCells !== false) throw new Error('工作表受保护，无法剪切或粘贴单元格格式。');
      assertWorkbookProtection(ast, entries, { kind: 'sheet.setRange', sheetId: id,
        startCell: formatXlsxCellReference(bounds.start), values: Array.from({length:height}, () => Array<null>(width).fill(null)) });
    }
    return;
  }
  if (kind === 'sheet.moveCell' || kind === 'sheet.copyCell') {
    const paste = kind === 'sheet.moveCell' ? 'all' : command.paste ?? 'all';
    const writes = [[command.destinationSheetId, command.destinationCell]];
    if (kind === 'sheet.moveCell') writes.push([command.sourceSheetId,command.sourceCell]);
    for (const [id, cell] of writes) {
      if (typeof id !== 'string') continue;
      const protection = ast.worksheets.get(id)?.protection;
      if (!protection?.sheet) continue;
      if (paste === 'validation') throw new Error('工作表受保护，无法粘贴数据验证规则。');
      if ((paste === 'formats' || paste === 'all') && protection.formatCells !== false) {
        throw new Error('工作表受保护，无法剪切或粘贴单元格格式。');
      }
      if (paste !== 'formats') assertWorkbookProtection(ast,entries,{kind:'sheet.setCell',sheetId:id,cell});
    }
    return;
  }
  if (!kind.startsWith('sheet.') || kind === 'sheet.setTabColor') return;
  const key = command.sheetId ?? command.sheet ?? command.targetSheetId;
  if (typeof key !== 'string') return;
  const sheet = ast.worksheets.get(key) ?? [...ast.worksheets.values()].find(row => row.name === key);
  const protection = sheet?.protection;
  if (!sheet || !protection?.sheet) return;
  if (protectedViewCommands.has(kind)) return;
  if (kind === 'sheet.setProtection') {
    if ((!protection.verifier || unlock) && command.protection === null) return;
    throw new Error('请先解除现有工作表保护，再改变保护设置。');
  }
  if (kind === 'sheet.setAutoFilterColumn' && protection.autoFilter === false) {
    const filter = command.tableId ? sheet.tables?.find(item=>item.id===command.tableId)?.filter : sheet.autoFilter;
    if (!filter?.reference || filter.reference!==command.reference)
      throw new Error('工作表受保护，只能使用现有筛选区域的列筛选。');
    return;
  }
  // Permission to sort does not grant write access to the locked records.
  // Walk the data rows only, using exactly the same checks as ordinary writes.
  const sorting=kind==='sheet.sortRange' && protection.sort===false;
  if (sorting || kind === 'sheet.setCell' || kind === 'sheet.setTypedCell' || kind === 'sheet.setRange') {
    const range = kind === 'sheet.setRange';
    const cell = sorting ? command.range : range ? command.startCell : command.cell;
    const values = range ? command.values : [[null]];
    if (typeof cell !== 'string' || !isList(values) || !values.every(isList)) {
      throw new Error('请输入有效的工作表单元格或区域。');
    }
    const bounds=sorting ? parseXlsxCellRangeReference(String(command.range)) : undefined;
    const { row, column } = bounds?.start ?? parseXlsxCellReference(cell);
    const height=bounds ? bounds.end.row-row+1 : values.length;
    const width=bounds ? bounds.end.column-column+1 : undefined;
    if (width && width*height>1_000_000) throw new Error('排序区域过大。');
    let styles: ReturnType<typeof parseXlsxStylesModel> | undefined;
    for (let r=sorting&&command.hasHeader===true?1:0;r<height;r++) {
      const count=width ?? itemAt(values, r).length;
      for (let c=0;c<count;c++) {
        const targetRow = row + r, targetColumn = column + c;
        const ref = formatXlsxCellReference({ row: targetRow, column: targetColumn });
        let locked = sheet.cellPresentations?.get(ref)?.resolvedStyle.protection.locked;
        if (locked === undefined) {
          const rowStyle = sheet.rows.find(item => item.index === targetRow && item.customFormat)?.styleIndex;
          const columnStyle = sheet.columnRanges?.findLast(item => item.min <= targetColumn && item.max >= targetColumn)?.styleIndex;
          styles ??= parseXlsxStylesModel(entries);
          locked = resolveXlsxCellFormat(styles, rowStyle ?? columnStyle ?? 0).protection?.locked !== false;
        }
        if (!sheetCellWritable(true, sheet.protectedRanges ?? [], targetRow, targetColumn, locked)) {
          throw new Error(`工作表受保护，单元格 ${ref} 已锁定。`);
        }
      }
    }
    return;
  }
  const field = kind === 'sheet.setOutline' ? (command.axis === 'row' ? 'formatRows' : 'formatColumns') : permissionFields.get(kind);
  if (field && protection[field] === false) {
    // Assigning another style can unlock an entire row or column.
    if ((kind==='sheet.setRowProperties' || kind==='sheet.setColumnProperties') &&
      (command.styleIndex!==undefined || command.customFormat!==undefined))
      throw new Error('工作表受保护，无法更改行列保护格式。');
    if (!(command.style && typeof command.style === 'object' && 'protection' in command.style)) return;
  }
  throw new Error('工作表受保护，无法执行此操作。');
}
