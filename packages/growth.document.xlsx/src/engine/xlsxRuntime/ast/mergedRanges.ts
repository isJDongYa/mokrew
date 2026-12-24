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
import { optionalField, omitUndefined } from '@mokrew/contracts/field-values';
import type {BookPreview, BoundWorksheet, GridEdit, PreviewCell, PreviewSheet, SpreadsheetSnapshot,
  XlsxMergedCellRangeModel, XlsxWorksheetCellModel} from '../spreadsheet/spreadsheetTypes.js';
import {markXlsxNodeEdited} from './workbookAst.js';
import { updateGridShape, updateSharedStringReferences } from './gridIndex.js';
import { planXlsxMergedMetadata } from './metadataBindings.js';
import { fallbackText, previewDataType } from '../spreadsheet/cellPresentation.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { describeXlsxMergeRange, validateMergedRange } from '../spreadsheet/mergedCellEditor.js';

type MergeCommand = Extract<GridEdit,{kind:'sheet.mergeCells'|'sheet.unmergeCells'}>;
type Worksheet = Exclude<BoundWorksheet,{opaqueSource:true}|{pages:object}>;
type Review = {code:string;severity:string;sheet:string;cell:string;count:number;range:string;cells:string[]};
type MergeChange = {
  metadata:ReturnType<typeof planXlsxMergedMetadata>;
  ranges:readonly XlsxMergedCellRangeModel[];
  edit:MergeCommand;
  changedRange:XlsxMergedCellRangeModel;
  structuralKind:'delete'|'insert';
  inverse:MergeCommand|ReturnType<typeof mergeInverse>;
  removedContent?:readonly XlsxWorksheetCellModel[];
};

export function editXlsxAstMergedRanges(ast: SpreadsheetSnapshot, command: MergeCommand, review?: Review[]) {
  if (!['sheet.mergeCells', 'sheet.unmergeCells'].includes(command.kind)) return undefined;
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet || worksheet.opaqueSource) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  if (worksheet.pages) return undefined;
  if (command.kind === 'sheet.unmergeCells') {
    const range = validateMergedRange(command.range);
    const existing = worksheet.mergedRanges.find(({ reference }) => reference === range.reference);
    if (!existing) throw new Error(`XLSX merged-cell range does not exist: ${range.reference}`);
    const metadata = planXlsxMergedMetadata(ast.metadataCatalog, worksheet, range, [], true);
    return mergedRangeChange(ast, worksheet, {
      metadata,
      ranges: Object.freeze(worksheet.mergedRanges.filter(({ reference }) => reference !== range.reference)),
      edit: Object.freeze({ kind: command.kind, sheetId: command.sheetId, range: range.reference }),
      changedRange: existing,
      structuralKind: 'delete',
      inverse: Object.freeze({
        kind: 'sheet.mergeCells', sheetId: command.sheetId,
        range: range.reference, discardCoveredContent: false,
      }),
    });
  }
  const { range, covered, destructive } = describeXlsxMergeRange(worksheet, command.range);
  if (destructive[0]) {
    const issue = {code:'XLSX_MERGE_CONFIRMATION',severity:'warning',sheet:command.sheetId,
      range:range.reference,cell:destructive[0].reference,count:destructive.length,
      cells:destructive.slice(0,32).map((cell)=>cell.reference)};
    if (review) review.push(issue);
    else if (command.discardCoveredContent !== true) throw Object.assign(
      new Error('XLSX merged-cell range covers cell content ('+issue.cells.join(', ')+'); set discardCoveredContent to merge'),issue);
  }
  const metadata = planXlsxMergedMetadata(ast.metadataCatalog, worksheet, range, covered, false);
  const clearedCells=new Set(destructive);
  const value = Object.freeze({
    id: `${command.sheetId}:merge:${range.reference}`,
    reference: range.reference,
    startCell: range.startCell,
    endCell: range.endCell,
    topLeftCell: range.startCell,
    rowCount: range.end.row - range.start.row + 1,
    columnCount: range.end.column - range.start.column + 1,
  });
  const ranges = [...worksheet.mergedRanges, value].sort(compareRanges);
  return mergedRangeChange(ast, worksheet, {
    metadata,
    ranges: Object.freeze(ranges),
    edit: Object.freeze({
      kind: command.kind, sheetId: command.sheetId,
      range: range.reference, discardCoveredContent: destructive.length > 0 || command.discardCoveredContent === true,
    }),
    changedRange: value,
    structuralKind: 'insert',
    // The compiler also removes empty, unstyled covered cells. Retire
    // those nodes in the candidate so a saved selection cannot change
    // from an explicit blank to an absent cell only on the next open.
    removedContent: covered.filter((cell) => clearedCells.has(cell) ||
      cell.styleIndex===undefined && !cell.phonetic && !cell.metadata),
    inverse: mergeInverse(command.sheetId, range.reference, destructive),
  });
}

export function projectXlsxMerges(ranges: readonly XlsxMergedCellRangeModel[]) {
  return ranges.map(({ reference, topLeftCell, rowCount, columnCount }) => {
    const { start } = parseXlsxCellRangeReference(reference);
    return { reference, topLeftCell, startRow: start.row, startColumn: start.column,
      endRow: start.row + rowCount - 1, endColumn: start.column + columnCount - 1 };
  });
}

export function mergedRangeCoveringCell(worksheet: {mergedRanges:readonly XlsxMergedCellRangeModel[]}, row: number, column: number) {
  return worksheet.mergedRanges.find(({ reference }) => {
    const range = parseXlsxCellRangeReference(reference);
    return row >= range.start.row && row <= range.end.row
      && column >= range.start.column && column <= range.end.column;
  });
}

function mergeInverse(sheetId: string, range: string, removedContent: readonly XlsxWorksheetCellModel[]) {
  const unmerge = Object.freeze({ kind: 'sheet.unmergeCells', sheetId, range });
  if (!removedContent.length) return unmerge;
  const restore = removedContent.map(cell => Object.freeze({
    kind: 'sheet.setTypedCell', sheetId, cell: cell.reference, content: cell.content ?? { kind: 'blank' },
    ...(cell.formula ? { formula: cell.formula } : {}),
  }));
  return Object.freeze({ kind: 'document.batch', commands: Object.freeze([unmerge, ...restore]) });
}

function clearCoveredPreview(preview: BookPreview, sheetId: string, cleared: Set<string>, cells: ReadonlyMap<string, XlsxWorksheetCellModel>, shape: NonNullable<ReturnType<typeof updateGridShape>>) {
  const present = new Set(shape.rows.map((row)=>row.index));
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map((sheet) => {
    if (sheet.id !== sheetId) return sheet;
    return Object.freeze({ ...sheet, maxColumn:shape.maxColumn,
      maxRow:Math.max(shape.maxRow,shape.rows.at(-1)?.index ?? 0),
      rows: Object.freeze(sheet.rows.filter((row) => present.has(row.index)).map((row) => {
      if (!row.cells.some((cell) => cleared.has(cell.ref))) return row;
      return Object.freeze({ ...row, cells: Object.freeze(row.cells.filter((cell) => !cleared.has(cell.ref) || cells.has(cell.ref)).map((cell) => {
        if (!cleared.has(cell.ref)) return cell;
        const { formula, formulaBarValue, rawValue, value, dataType, richText, textKind,
          cellImage, temporal, ...blank } = cell;
        if ('formulaDiagnostic' in blank) delete blank.formulaDiagnostic;
        return Object.freeze({ ...blank, value: '', occupied:false });
      })) });
    })) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function applyMetadataPreview(preview: BookPreview, worksheet: Worksheet,
  originals: ReadonlyMap<string,XlsxWorksheetCellModel>, changed: ReadonlyMap<string,XlsxWorksheetCellModel>,
  cleared: Set<string>, sharedStrings: SpreadsheetSnapshot['sharedStrings']) {
  const visible = [...changed].filter(([ref, cell]) => !cleared.has(ref)
    && cell.metadata?.richValue !== originals.get(ref)?.metadata?.richValue);
  if (!visible.length) return preview;
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map((sheet) => {
    if (sheet.id !== worksheet.id) return sheet;
    const rows = new Map<number, PreviewSheet['rows'][number]>(sheet.rows.map((row) => [row.index, row]));
    const rewritten = new Map<number,PreviewCell[]>();
    for (const [ref, cell] of visible) {
      const row = rewritten.get(cell.row) ?? [...(rows.get(cell.row)?.cells ?? [])];
      rewritten.set(cell.row, row);
      const index = row.findIndex((item) => item.ref === ref);
      const rich = cell.metadata?.richValue;
      if (!rich && index < 0) continue;
      const source: PreviewCell = row[index] ?? { ref, row: cell.row, column: cell.column, value: '' };
      const { dataType: _oldRich, ...rest } = source;
      const presentation = worksheet.cellPresentations.get(ref);
      const content = cell.content;
      const raw = content?.kind === 'sharedString' ? sharedStrings[content.index]?.text
        : content?.kind === 'inlineString' ? content.value.text
        : content && 'value' in content ? content.value : undefined;
      const fallback = presentation?.displayValue ?? raw ?? '';
      const value = rich ? rich.displayText ?? fallbackText(rich) ?? fallback : fallback;
      const next = Object.freeze({ ...rest, value, formulaBarValue: source.formula ? `=${source.formula}` : String(value ?? ''),
        ...(rich ? { dataType: previewDataType(rich, sheet.showDataTypeIcons ?? true) } : {}) });
      if (index < 0) row.push(next);
      else row[index] = next;
    }
    for (const [index, cells] of rewritten) rows.set(index, Object.freeze({ ...rows.get(index), index,
      cells: Object.freeze(cells.sort((a,b) => a.column - b.column)) }));
    return Object.freeze({ ...sheet, rows: Object.freeze([...rows.values()].sort((a,b) => a.index - b.index)) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function mergedRangeChange(ast: SpreadsheetSnapshot, worksheet: Worksheet, options: MergeChange) {
  const { metadata } = options;
  const worksheets = new Map(ast.worksheets);
  const rootMeta = markXlsxNodeEdited(ast.meta);
  const cleared = new Set<string>((options.removedContent ?? []).map((cell) => cell.reference));
  const originals = new Map<string,XlsxWorksheetCellModel>(worksheet.cells.map((cell) => [cell.reference, cell]));
  const cells = new Map(originals);
  for (const [ref, next] of metadata?.cells ?? []) cells.set(ref, next);
  for (const ref of new Set([...cleared, ...(metadata?.cells.keys() ?? [])])) {
    const current = cells.get(ref);
    if (!current) continue;
    let next: typeof current = current;
    if (cleared.has(ref)) {
      const { content, formula, formulaResultSource, storageType, ...blank } = current;
      next = Object.freeze({ ...blank, storageType: 'n' });
    }
    if (next.content !== undefined || next.formula || next.metadata || next.styleIndex !== undefined || next.phonetic) cells.set(ref, next);
    else cells.delete(ref);
  }
  // Retire the same entries in the live AST that the compiler removes. The
  // merged rectangle itself contributes to the used extent, even if empty.
  const changedRefs = new Set([...cleared, ...(metadata?.cells.keys() ?? [])]);
  const plans = [...changedRefs].flatMap(ref => {
    const previous=originals.get(ref), nextSemantic=cells.get(ref), reference=previous??nextSemantic;
    return reference ? [omitUndefined({previous,nextSemantic,reference})] : [];
  });
  const sharedStrings = updateSharedStringReferences(ast.sharedStrings,plans);
  const sorted = Object.freeze([...cells.values()].sort((a,b) => a.row - b.row || a.column - b.column));
  const shape = updateGridShape(worksheet, sorted, plans, options.ranges);
  if (!shape) throw new Error('XLSX merge did not update the worksheet extent');
  const cellPresentations = cleared.size ? new Map(worksheet.cellPresentations) : undefined;
  if (cellPresentations) for (const ref of cleared) {
    if (!cells.has(ref)) cellPresentations.delete(ref);
    else {
      const prior=cellPresentations.get(ref);
      if (!prior) continue;
      const { displayValue, temporal, numberFormatEvaluation, ...style } = prior;
      cellPresentations.set(ref,Object.freeze(style));
    }
  }
  worksheets.set(worksheet.id, Object.freeze({
    ...worksheet, cells:sorted, cellPresentations:cellPresentations??worksheet.cellPresentations, rows:shape.rows, dimension:shape.dimension,
    mergedRanges: options.ranges,
    meta: markXlsxNodeEdited(worksheet.meta),
  }));
  const nodeId = `xlsx:merged-range:${worksheet.id}:${options.changedRange.reference}`;
  const cellChanges = [...changedRefs].map(ref => {
    const before = originals.get(ref), after = cells.get(ref);
    return Object.freeze({ kind: before && after ? 'replace' : before ? 'delete' : 'insert',
      nodeId: `xlsx:cell:${worksheet.id}:${ref}`, ...optionalField('before', before), ...optionalField('after', after) });
  });
  const changedNodeIds = Object.freeze([nodeId, ...cellChanges.map(change => change.nodeId)]);
  const edit = Object.freeze({ ...options.edit,
    ...(ast.metadataCatalog ? { metadataPlan: metadata?.write ?? { additions: [], patches: [] } as const } : {}) });
  let preview: BookPreview = clearCoveredPreview(ast.preview, worksheet.id, cleared, cells, shape);
  if (metadata) preview = applyMetadataPreview(preview, worksheet, originals, metadata.cells, cleared, ast.sharedStrings);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      sharedStrings,
      ...(sharedStrings !== ast.sharedStrings && {sharedStringCountsDirty:true}),
      ...optionalField('metadataCatalog', metadata?.catalog ?? ast.metadataCatalog),
      preview,
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      gridEdits: Object.freeze([...ast.gridEdits, edit]),
      formulaCacheEdits: cleared.size
        ? Object.freeze(ast.formulaCacheEdits.filter((edit) => edit.sheetId !== worksheet.id || !cleared.has(edit.reference)))
        : ast.formulaCacheEdits,
    }),
    changed: true,
    changedNodeIds,
    structuralChanges: Object.freeze([Object.freeze({
      kind: options.structuralKind, nodeId,
      parentNodeId: `xlsx:worksheet:${worksheet.id}:merged-ranges`,
    }), ...cellChanges]),
    inverse: metadata ? Object.freeze({ kind: 'xlsx.internal.restore', commandKind: edit.kind }) : options.inverse,
  });
}
function compareRanges(left: XlsxMergedCellRangeModel, right: XlsxMergedCellRangeModel) {
  const a = parseXlsxCellRangeReference(left.reference);
  const b = parseXlsxCellRangeReference(right.reference);
  return a.start.row - b.start.row || a.start.column - b.start.column
    || a.end.row - b.end.row || a.end.column - b.end.column;
}
