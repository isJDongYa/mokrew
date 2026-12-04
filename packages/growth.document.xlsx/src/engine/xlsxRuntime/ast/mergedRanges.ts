// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.xlsx/src/xlsxRuntime/ast/mergedRanges.mjs
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { planXlsxMergedMetadata } from './metadataBindings.js';
import { fallbackText, previewDataType } from '../preview/spreadsheet.js';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';

const MAX_MERGED_RANGE_CELLS = 100_000;

export function editXlsxAstMergedRanges(ast, command) {
  if (!['sheet.mergeCells', 'sheet.unmergeCells'].includes(command.kind)) return undefined;
  const worksheet = ast.worksheets.get(command.sheetId);
  if (!worksheet || worksheet.opaqueSource) throw new Error(`XLSX worksheet was not found: ${command.sheetId}`);
  const range = validatedRange(command.range);
  const existingIndex = worksheet.mergedRanges.findIndex(({ reference }) => reference === range.reference);
  if (command.kind === 'sheet.unmergeCells') {
    if (existingIndex < 0) throw new Error(`XLSX merged-cell range does not exist: ${range.reference}`);
    const metadata = planXlsxMergedMetadata(ast.metadataCatalog, worksheet, range, [], true);
    return mergedRangeChange(ast, worksheet, {
      metadata,
      ranges: Object.freeze(worksheet.mergedRanges.filter(({ reference }) => reference !== range.reference)),
      edit: Object.freeze({ kind: command.kind, sheetId: command.sheetId, range: range.reference }),
      changedRange: worksheet.mergedRanges[existingIndex],
      structuralKind: 'delete',
      inverse: Object.freeze({
        kind: 'sheet.mergeCells', sheetId: command.sheetId,
        range: range.reference, discardCoveredContent: false,
      }),
    });
  }
  const overlap = worksheet.mergedRanges.find((candidate) => rangesOverlap(parseXlsxCellRangeReference(candidate.reference), range));
  if (overlap) throw new Error(`XLSX merged-cell range overlaps ${overlap.reference}: ${range.reference}`);
  const grouped = worksheet.cells.find((cell) => inside(cell, range)
    && (cell.formulaMembership !== undefined || (cell.formula && cell.formula.kind !== 'normal')));
  if (grouped) throw new Error(`XLSX merged-cell edit would corrupt a formula group at ${grouped.reference}`);
  const covered = worksheet.cells.filter((cell) => cell.reference !== range.startCell && inside(cell, range));
  const destructive = covered.filter((cell) => cell.content !== undefined || cell.formula !== undefined || cell.metadata?.richValue);
  if (destructive.length > 0 && command.discardCoveredContent !== true) {
    throw new Error(`XLSX merged-cell range covers cell content (${destructive.map(({ reference }) => reference).join(', ')}); set discardCoveredContent to merge`);
  }
  const metadata = planXlsxMergedMetadata(ast.metadataCatalog, worksheet, range, covered, false);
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
      range: range.reference, discardCoveredContent: command.discardCoveredContent === true,
    }),
    changedRange: value,
    structuralKind: 'insert',
    removedContent: destructive,
    inverse: mergeInverse(command.sheetId, range.reference, destructive),
  });
}

export function projectXlsxMerges(ranges) {
  return ranges.map(({ reference, topLeftCell, rowCount, columnCount }) => {
    const { start } = parseXlsxCellRangeReference(reference);
    return { reference, topLeftCell, startRow: start.row, startColumn: start.column,
      endRow: start.row + rowCount - 1, endColumn: start.column + columnCount - 1 };
  });
}

export function mergedRangeCoveringCell(worksheet, row, column) {
  return worksheet.mergedRanges.find(({ reference }) => {
    const range = parseXlsxCellRangeReference(reference);
    return row >= range.start.row && row <= range.end.row
      && column >= range.start.column && column <= range.end.column;
  });
}

function mergeInverse(sheetId, range, removedContent) {
  const unmerge = Object.freeze({ kind: 'sheet.unmergeCells', sheetId, range });
  if (!removedContent.length) return unmerge;
  const restore = removedContent.map(cell => Object.freeze({
    kind: 'sheet.setTypedCell', sheetId, cell: cell.reference, content: cell.content ?? { kind: 'blank' },
    ...(cell.formula ? { formula: cell.formula } : {}),
  }));
  return Object.freeze({ kind: 'document.batch', commands: Object.freeze([unmerge, ...restore]) });
}

function clearCoveredPreview(preview, sheetId, cleared) {
  if (!cleared.size) return preview;
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map(sheet => {
    if (sheet.id !== sheetId) return sheet;
    return Object.freeze({ ...sheet, rows: Object.freeze(sheet.rows.map(row => {
      if (!row.cells.some(cell => cleared.has(cell.ref))) return row;
      return Object.freeze({ ...row, cells: Object.freeze(row.cells.map(cell => {
        if (!cleared.has(cell.ref)) return cell;
        const { formula, formulaBarValue, rawValue, value, dataType, richText, ...blank } = cell;
        return Object.freeze({ ...blank, value: '' });
      })) });
    })) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function applyMetadataPreview(preview, worksheet, originals, changed, cleared, sharedStrings) {
  const visible = [...changed].filter(([ref, cell]) => !cleared.has(ref)
    && cell.metadata?.richValue !== originals.get(ref)?.metadata?.richValue);
  if (!visible.length) return preview;
  const workbook = preview.workbook;
  const sheets = workbook.sheets.map(sheet => {
    if (sheet.id !== worksheet.id) return sheet;
    const rows = new Map(sheet.rows.map(row => [row.index, row]));
    const rewritten = new Map();
    for (const [ref, cell] of visible) {
      const row = rewritten.get(cell.row) ?? [...(rows.get(cell.row)?.cells ?? [])];
      rewritten.set(cell.row, row);
      const index = row.findIndex(item => item.ref === ref);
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
      cells: Object.freeze(cells.sort((a,b) => a.column - b.column)) }));
    return Object.freeze({ ...sheet, rows: Object.freeze([...rows.values()].sort((a,b) => a.index - b.index)) });
  });
  return Object.freeze({ ...preview, workbook: Object.freeze({ ...workbook, sheets: Object.freeze(sheets) }) });
}

function mergedRangeChange(ast, worksheet, options) {
  const { metadata } = options;
  const worksheets = new Map(ast.worksheets);
  const rootMeta = dirtyMeta(ast.meta);
  const cleared = new Set((options.removedContent ?? []).map(cell => cell.reference));
  const originals = new Map(worksheet.cells.map(cell => [cell.reference, cell]));
  const cells = new Map(originals);
  for (const [ref, next] of metadata?.cells ?? []) cells.set(ref, next);
  for (const ref of new Set([...cleared, ...(metadata?.cells.keys() ?? [])])) {
    const current = cells.get(ref);
    if (!current) continue;
    let next = current;
    if (cleared.has(ref)) {
      const { content, formula, storageType, ...blank } = current;
      next = Object.freeze({ ...blank, storageType: 'n' });
    }
    if (next.content !== undefined || next.formula || next.metadata || next.styleIndex !== undefined || next.phonetic) cells.set(ref, next);
    else cells.delete(ref);
  }
  worksheets.set(worksheet.id, Object.freeze({
    ...worksheet,
    cells: Object.freeze([...cells.values()].sort((a,b) => a.row - b.row || a.column - b.column)),
    mergedRanges: options.ranges,
    meta: dirtyMeta(worksheet.meta),
  }));
  const nodeId = `xlsx:merged-range:${worksheet.id}:${options.changedRange.reference}`;
  const changedRefs = new Set([...cleared, ...(metadata?.cells.keys() ?? [])]);
  const cellChanges = [...changedRefs].map(ref => {
    const before = originals.get(ref), after = cells.get(ref);
    return Object.freeze({ kind: before && after ? 'replace' : before ? 'delete' : 'insert',
      nodeId: `xlsx:cell:${worksheet.id}:${ref}`, before, after });
  });
  const changedNodeIds = Object.freeze([nodeId, ...cellChanges.map(change => change.nodeId)]);
  const edit = Object.freeze({ ...options.edit,
    ...(ast.metadataCatalog ? { metadataPlan: metadata?.write ?? { additions: [], patches: [] } } : {}) });
  let preview = clearCoveredPreview(ast.preview, worksheet.id, cleared);
  if (metadata) preview = applyMetadataPreview(preview, worksheet, originals, metadata.cells, cleared, ast.sharedStrings);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      workbook: Object.freeze({ ...ast.workbook, meta: rootMeta }),
      worksheets,
      metadataCatalog: metadata?.catalog ?? ast.metadataCatalog,
      preview,
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      gridEdits: Object.freeze([...ast.gridEdits, edit]),
      formulaCacheEdits: cleared.size
        ? Object.freeze(ast.formulaCacheEdits.filter(edit => edit.sheetId !== worksheet.id || !cleared.has(edit.reference)))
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
function validatedRange(value) {
  const range = parseXlsxCellRangeReference(value);
  const size = (range.end.row - range.start.row + 1) * (range.end.column - range.start.column + 1);
  if (size < 2) throw new Error(`XLSX merged-cell range must contain at least two cells: ${range.reference}`);
  if (size > MAX_MERGED_RANGE_CELLS) {
    throw new RangeError(`XLSX merged-cell range exceeds ${MAX_MERGED_RANGE_CELLS} cells: ${range.reference}`);
  }
  return range;
}

function rangesOverlap(left, right) {
  return left.start.column <= right.end.column && left.end.column >= right.start.column
    && left.start.row <= right.end.row && left.end.row >= right.start.row;
}

function inside(cell, range) {
  return cell.row >= range.start.row && cell.row <= range.end.row
    && cell.column >= range.start.column && cell.column <= range.end.column;
}

function compareRanges(left, right) {
  const a = parseXlsxCellRangeReference(left.reference);
  const b = parseXlsxCellRangeReference(right.reference);
  return a.start.row - b.start.row || a.start.column - b.start.column
    || a.end.row - b.end.row || a.end.column - b.end.column;
}

function dirtyMeta(meta) {
  if (meta.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
