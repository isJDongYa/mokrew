import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { updateGridShape, updateSharedStringReferences } from './gridIndex.js';
import { planXlsxMergedMetadata } from './metadataBindings.js';
import { fallbackText, previewDataType } from '../spreadsheet/cellPresentation.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { describeXlsxMergeRange, validateMergedRange } from '../spreadsheet/mergedCellEditor.js';

export function editXlsxAstMergedRanges(ast: Record<string, any>, command: Record<string, any>, review: any[]) {
  if (!['sheet.mergeCells', 'sheet.unmergeCells'].includes(command.kind)) return undefined;
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet || worksheet.opaqueSource) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  if (command.kind === 'sheet.unmergeCells') {
    const range = validateMergedRange(command.range);
    const existingIndex = worksheet.mergedRanges.findIndex(({ reference }: Record<string, any>) => reference === range.reference);
    if (existingIndex < 0) throw new Error(`XLSX merged-cell range does not exist: ${range.reference}`);
    const metadata = planXlsxMergedMetadata(ast.metadataCatalog, worksheet, range, [], true);
    return mergedRangeChange(ast, worksheet, {
      metadata,
      ranges: Object.freeze(worksheet.mergedRanges.filter(({ reference }: Record<string, any>) => reference !== range.reference)),
      edit: Object.freeze({ kind: command.kind, sheetId: command.sheetId, range: range.reference }),
      changedRange: worksheet.mergedRanges[existingIndex],
      structuralKind: 'delete',
      inverse: Object.freeze({
        kind: 'sheet.mergeCells', sheetId: command.sheetId,
        range: range.reference, discardCoveredContent: false,
      }),
    });
  }
  const { range, covered, destructive } = describeXlsxMergeRange(worksheet, command.range);
  if (destructive.length > 0) {
    const issue = {code:'XLSX_MERGE_CONFIRMATION',severity:'warning',sheet:command.sheetId,
      range:range.reference,cell:destructive[0].reference,count:destructive.length,
      cells:destructive.slice(0,32).map((cell: Record<string, any>)=>cell.reference)};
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
    removedContent: covered.filter((cell: Record<string, any>) => clearedCells.has(cell) ||
      cell.styleIndex===undefined && !cell.phonetic && !cell.metadata),
    inverse: mergeInverse(command.sheetId, range.reference, destructive),
  });
}

export function projectXlsxMerges(ranges: any[]) {
  return ranges.map(({ reference, topLeftCell, rowCount, columnCount }) => {
    const { start } = parseXlsxCellRangeReference(reference);
    return { reference, topLeftCell, startRow: start.row, startColumn: start.column,
      endRow: start.row + rowCount - 1, endColumn: start.column + columnCount - 1 };
  });
}

export function mergedRangeCoveringCell(worksheet: Record<string, any>, row: number, column: number) {
  return worksheet.mergedRanges.find(({ reference }: Record<string, any>) => {
    const range = parseXlsxCellRangeReference(reference);
    return row >= range.start.row && row <= range.end.row
      && column >= range.start.column && column <= range.end.column;
  });
}

function mergeInverse(sheetId: string, range: string, removedContent: any[]) {
  const unmerge = Object.freeze({ kind: 'sheet.unmergeCells', sheetId, range });
  if (!removedContent.length) return unmerge;
  const restore = removedContent.map(cell => Object.freeze({
    kind: 'sheet.setTypedCell', sheetId, cell: cell.reference, content: cell.content ?? { kind: 'blank' },
    ...(cell.formula ? { formula: cell.formula } : {}),
  }));
  return Object.freeze({ kind: 'document.batch', commands: Object.freeze([unmerge, ...restore]) });
}

function clearCoveredPreview(preview: Record<string, any>, sheetId: string, cleared: Set<string>, cells: ReadonlyMap<string, unknown>, shape: Record<string, any>) {
  const present = new Set(shape.rows.map((row: Record<string, any>)=>row.index));
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map((sheet: Record<string, any>) => {
    if (sheet.id !== sheetId) return sheet;
    return Object.freeze({ ...sheet, maxColumn:shape.maxColumn,
      maxRow:Math.max(shape.maxRow,shape.rows.at(-1)?.index ?? 0),
      rows: Object.freeze(sheet.rows.filter((row: Record<string, any>) => present.has(row.index)).map((row: Record<string, any>) => {
      if (!row.cells.some((cell: Record<string, any>) => cleared.has(cell.ref))) return row;
      return Object.freeze({ ...row, cells: Object.freeze(row.cells.filter((cell: Record<string, any>) => !cleared.has(cell.ref) || cells.has(cell.ref)).map((cell: Record<string, any>) => {
        if (!cleared.has(cell.ref)) return cell;
        const { formula, formulaBarValue, rawValue, value, dataType, richText, textKind,
          cellImage, temporal, formulaDiagnostic, ...blank } = cell;
        return Object.freeze({ ...blank, value: '', occupied:false });
      })) });
    })) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function applyMetadataPreview(preview: Record<string, any>, worksheet: Record<string, any>, originals: Map<any, any>, changed: any[], cleared: Set<string>, sharedStrings: Record<string, any>) {
  const visible = [...changed].filter(([ref, cell]) => !cleared.has(ref)
    && cell.metadata?.richValue !== originals.get(ref)?.metadata?.richValue);
  if (!visible.length) return preview;
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map((sheet: Record<string, any>) => {
    if (sheet.id !== worksheet.id) return sheet;
    const rows = new Map<number, Record<string, any>>(sheet.rows.map((row: Record<string, any>) => [row.index, row]));
    const rewritten = new Map();
    for (const [ref, cell] of visible) {
      const row = rewritten.get(cell.row) ?? [...((rows.get(cell.row) as { cells: any })?.cells ?? [])];
      rewritten.set(cell.row, row);
      const index = row.findIndex((item: Record<string, any>) => item.ref === ref);
      const rich = cell.metadata?.richValue;
      if (!rich && index < 0) continue;
      const source = row[index] ?? { ref, row: cell.row, column: cell.column, value: '' };
      const { dataType: _oldRich, ...rest } = source;
      const presentation = worksheet.cellPresentations.get(ref);
      const content = cell.content;
      const raw = content?.kind === 'sharedString' ? sharedStrings[content.index]?.text : content?.value?.text ?? content?.value;
      const fallback = presentation?.displayValue ?? raw ?? '';
      const value = rich ? rich.displayText ?? fallbackText(rich) ?? fallback : fallback;
      const next = Object.freeze({ ...rest, value, formulaBarValue: source.formula ? `=${source.formula}` : String(value ?? ''),
        ...(rich ? { dataType: previewDataType(rich, sheet.showDataTypeIcons ?? true) } : {}) });
      if (index < 0) row.push(next);
      else row[index] = next;
    }
    for (const [index, cells] of rewritten) rows.set(index, Object.freeze({ ...rows.get(index), index,
      cells: Object.freeze(cells.sort((a: Record<string, any>,b: Record<string, any>) => a.column - b.column)) }));
    return Object.freeze({ ...sheet, rows: Object.freeze([...rows.values()].sort((a,b) => (a as { index: number }).index - (b as { index: number }).index)) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function mergedRangeChange(ast: Record<string, any>, worksheet: Record<string, any>, options: Record<string, any>) {
  const { metadata } = options;
  const worksheets = new Map(ast.worksheets);
  const rootMeta = dirtyMeta(ast.meta);
  const cleared = new Set<string>((options.removedContent ?? []).map((cell: Record<string, any>) => cell.reference));
  const originals = new Map<string, Record<string, any> & { row: number; column: number }>(worksheet.cells.map((cell: Record<string, any>) => [cell.reference, cell]));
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
  const plans = [...changedRefs].map(ref => ({
    previous: originals.get(ref), nextSemantic: cells.get(ref), reference: originals.get(ref) ?? cells.get(ref),
  }));
  const sharedStrings = updateSharedStringReferences(ast.sharedStrings,plans as Parameters<typeof updateSharedStringReferences>[1]);
  const sorted = Object.freeze([...cells.values()].sort((a,b) => (a as { row: any }).row - (b as { row: any }).row || (a as { column: any }).column - (b as { column: any }).column));
  const shape = updateGridShape(worksheet as Parameters<typeof updateGridShape>[0], sorted, plans as Parameters<typeof updateGridShape>[2], options.ranges);
  const cellPresentations = cleared.size ? new Map(worksheet.cellPresentations) : worksheet.cellPresentations;
  for (const ref of cleared) {
    if (!cells.has(ref)) cellPresentations.delete(ref);
    else if (cellPresentations.has(ref)) {
      const { displayValue, temporal, numberFormatEvaluation, ...style } = cellPresentations.get(ref);
      cellPresentations.set(ref,Object.freeze(style));
    }
  }
  worksheets.set(worksheet.id, Object.freeze({
    ...worksheet, cells:sorted, cellPresentations, rows:shape!.rows, dimension:shape!.dimension,
    mergedRanges: options.ranges,
    meta: dirtyMeta(worksheet.meta),
  }));
  const nodeId = `xlsx:merged-range:${worksheet.id}:${options.changedRange.reference}`;
  const cellChanges = [...changedRefs].map(ref => {
    const before = originals.get(ref), after = cells.get(ref);
    return Object.freeze({ kind: before && after ? 'replace' : before ? 'delete' : 'insert',
      nodeId: `xlsx:cell:${worksheet.id}:${ref}`, before, after });
  });
  const changedNodeIds = Object.freeze([nodeId, ...cellChanges.map(change => change.nodeId)]);
  const edit = Object.freeze({ ...options.edit,
    ...(ast.metadataCatalog ? { metadataPlan: metadata?.write ?? { additions: [], patches: [] } } : {}) });
  let preview: Record<string, any> = clearCoveredPreview(ast.preview, worksheet.id, cleared, cells, shape!);
  if (metadata) preview = applyMetadataPreview(preview, worksheet, originals, metadata.cells, cleared, ast.sharedStrings);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      sharedStrings,
      ...(sharedStrings !== ast.sharedStrings && {sharedStringCountsDirty:true}),
      metadataCatalog: metadata?.catalog ?? ast.metadataCatalog,
      preview,
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      gridEdits: Object.freeze([...ast.gridEdits, edit]),
      formulaCacheEdits: cleared.size
        ? Object.freeze(ast.formulaCacheEdits.filter((edit: Record<string, any>) => edit.sheetId !== worksheet.id || !cleared.has(edit.reference)))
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
function compareRanges(left: Record<string, any>, right: Record<string, any>) {
  const a = parseXlsxCellRangeReference(left.reference);
  const b = parseXlsxCellRangeReference(right.reference);
  return a.start.row - b.start.row || a.start.column - b.start.column
    || a.end.row - b.end.row || a.end.column - b.end.column;
}

function dirtyMeta(meta: Record<string, any>) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
