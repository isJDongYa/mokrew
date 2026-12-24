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
import { omitUndefined, optionalField, isList } from '@mokrew/contracts/field-values';
import type { PresentationParagraph } from '../presentation/drawingModel.js';
import { isPresentationTable, type PresentationTable, type PresentationRow, type PresentationCell } from '../presentationTypes.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { identifyTracks } from './tableIdentity.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { allocatePptxTableTrackId, distributePptxTableTracks, resizedPptxTableHeight } from '../presentation/tableTracks.js';

export function tableItem<T>(items: readonly T[], index: number): T {
  const item = items[index];
  if (item === undefined) throw new Error('PPTX table index out of range: ' + index);
  return item;
}

type Position = Pick<PresentationCell, 'row' | 'column'>;
type TableContext = ReturnType<typeof tableContext>;
type TableRange = {top:number; left:number; height:number; width:number; origin?: PresentationCell; promote?: boolean};
type TrackCollection = 'rows' | 'columns';
export type TrackChange = {collection: TrackCollection; position: number; nativeTrackId?: number} &
  ({kind:'delete'; template?: never} | {kind:'insert' | 'move' | 'duplicate'; template:number});
export type TableGridMarkup = {
  gridChange?: TrackChange;
  gridChanges?: readonly TrackChange[];
  mergedText?: Position & { donors: readonly Position[] };
  promotions?: readonly (Position & {fromRow: number; fromColumn: number})[];
  clearedCells?: readonly Position[];
  mergeChanged?: boolean;
  frameHeight?: number;
};
type TableChange = TrackChange | (TableRange & {kind: 'merge' | 'split'})
  | {kind: 'restore'; collection: 'table'}
  | {kind: 'property'; collection: TrackCollection; property: 'width' | 'height'; before: number[]; after: number[]};

const TABLE_STRUCTURE_KINDS = new Set([
  'presentation.insertTableRow',
  'presentation.deleteTableRow',
  'presentation.moveTableRow',
  'presentation.duplicateTableRow',
  'presentation.insertTableColumn',
  'presentation.deleteTableColumn',
  'presentation.mergeTableCells',
  'presentation.splitTableCell',
  'presentation.distributeTableRows',
  'presentation.distributeTableColumns',
]);

export function editPptxAstTableStructure(ast: PresentationSnapshot, command: PresentationEdit, allocateTrack = allocatePptxTableTrackId) {
  if (command.kind === 'presentation.restoreTableStructureSnapshot') return restoreSnapshot(ast, command);
  if (!TABLE_STRUCTURE_KINDS.has(command.kind)) return undefined;
  const context = tableContext(ast, command.slideId, command.shapeId);
  const previousTable = context.table;
  if (command.kind === 'presentation.distributeTableRows' || command.kind === 'presentation.distributeTableColumns') {
    return distributeTracks(ast, command, context);
  }
  const mergeRanges = tableMergeRanges(previousTable);
  let rows = command.kind.endsWith('TableRow') ? identifyTracks(previousTable.rows) : [...previousTable.rows];
  let columns = command.kind.endsWith('TableColumn') ? identifyTracks(previousTable.columns) : [...previousTable.columns];
  let ranges: TableRange[] = mergeRanges;
  let structuralChange: TableChange;
  let mergedText: Readonly<{ row: number; column: number; donors: readonly Readonly<{ row: number; column: number }>[] }> | undefined;

  if (command.kind === 'presentation.moveTableRow' || command.kind === 'presentation.duplicateTableRow') {
    const copying = command.kind === 'presentation.duplicateTableRow';
    const source = tableMemberIndex(command.rowId, previousTable.id, 'row', rows.length);
    const reference = tableMemberIndex(command.referenceRowId, previousTable.id, 'row', rows.length);
    const gap = reference + (insertionPosition(command.position) === 'after' ? 1 : 0);
    const position = gap - Number(!copying && source < gap);
    if (!copying && position === source) {
      return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
    }
    if (copying && previousTable.locks?.noResize) throw new Error('PPTX table resize is locked (noResize)');
    if (previousTable.locks?.noTextEdit) throw new Error('PPTX table text editing is locked (noTextEdit)');
    if (copying && (rows.length + 1) * columns.length > 1_000_000) throw new RangeError('The resulting PPTX table grid is too large');
    // Remap by original row identity, including every horizontal merge. A
    // single-row operation must never bisect a vertically merged region.
    const order = rows.map((_, index) => index);
    if (!copying) order.splice(source, 1);
    order.splice(position, 0, copying ? -1 : source);
    const destination = new Map(order.map((id, index) => [id, index]));
    ranges = ranges.flatMap(range => {
      const end = range.top + range.height;
      if (range.height > 1 && ((range.top <= source && source < end) || (range.top < gap && gap < end))) {
        throw new Error('PPTX row operation would split a vertically merged range');
      }
      const top = destination.get(range.top);
      if (top === undefined) throw new Error('PPTX merged cell row is outside the table');
      const mapped = { ...range, top };
      return copying && range.top === source ? [mapped, { ...range, top: position }] : [mapped];
    });
    const nativeTrackId = copying ? allocateTrack(rows.map(row => row.nativeId)) : tableItem(rows, source).nativeId;
    rows = order.map(index => index < 0 ? omitUndefined({ ...tableItem(rows, source), nativeId: nativeTrackId }) : tableItem(rows, index));
    structuralChange = { kind: copying ? 'duplicate' : 'move', collection: 'rows', position, template: source, ...optionalField('nativeTrackId', nativeTrackId) };
  } else if (command.kind === 'presentation.insertTableRow') {
    const index = tableMemberIndex(command.referenceRowId, previousTable.id, 'row', rows.length);
    const position = insertionPosition(command.position);
    const insertedAt = index + (position === 'after' ? 1 : 0);
    ranges = ranges.flatMap(range => {
      const { top, left, height, width } = range;
      const end = top + height;
      if (top < insertedAt && insertedAt < end) return [{ ...range, height: height + 1 }];
      const moved = insertedAt <= top ? { ...range, top: top + 1 } : range;
      // At a boundary the blank row inherits only its template's horizontal spans.
      return width > 1 && top <= index && index < end
        ? [moved, { top: insertedAt, left, height: 1, width }] : [moved];
    });
    const nativeTrackId = allocateTrack(rows.map(row => row.nativeId));
    rows.splice(insertedAt, 0, blankRow(tableItem(rows, index), nativeTrackId));
    command = omitUndefined({ ...command, nativeTrackId });
    structuralChange = { kind: 'insert', collection: 'rows', position: insertedAt, template: index, ...optionalField('nativeTrackId', nativeTrackId) };
  } else if (command.kind === 'presentation.deleteTableRow') {
    if (rows.length <= 1) throw new Error('PPTX table must retain at least one row');
    const index = tableMemberIndex(command.rowId, previousTable.id, 'row', rows.length);
    ranges = ranges.flatMap((range) => {
      if (index < range.top) return [{ ...range, top: range.top - 1 }];
      if (index >= range.top + range.height) return [range];
      if (range.height === 1) return [];
      return [{ ...range, height: range.height - 1, promote: index === range.top }];
    });
    rows.splice(index, 1);
    rows = promoteMergeOrigins(rows, ranges);
    structuralChange = { kind: 'delete', collection: 'rows', position: index };
  } else if (command.kind === 'presentation.insertTableColumn') {
    const index = tableMemberIndex(command.referenceColumnId, previousTable.id, 'column', columns.length);
    const position = insertionPosition(command.position);
    const insertedAt = index + (position === 'after' ? 1 : 0);
    ranges = ranges.map((range) => ({
      ...range,
      left: insertedAt <= range.left ? range.left + 1 : range.left,
      width: insertedAt > range.left && insertedAt < range.left + range.width
        ? range.width + 1 : range.width,
    }));
    const width = positiveSafeInteger(tableItem(columns, index).width, 'table column width');
    if (width < 2) throw new RangeError('PPTX table column is too narrow to split');
    const firstWidth = Math.floor(width / 2);
    const secondWidth = width - firstWidth;
    const nativeTrackId = allocateTrack(columns.map(column => column.nativeId));
    columns[index] = Object.freeze({
      ...tableItem(columns, index), width: position === 'before' ? secondWidth : firstWidth,
    });
    columns.splice(insertedAt, 0, Object.freeze(omitUndefined({
      ...tableItem(columns, index), width: position === 'before' ? firstWidth : secondWidth,
      nativeId: nativeTrackId,
    })));
    command = omitUndefined({ ...command, nativeTrackId });
    rows = rows.map((row) => {
      const cells = [...row.cells];
      cells.splice(insertedAt, 0, blankCell(tableItem(cells, index)));
      return Object.freeze({ ...row, cells: Object.freeze(cells) });
    });
    structuralChange = { kind: 'insert', collection: 'columns', position: insertedAt, template: index, ...optionalField('nativeTrackId', nativeTrackId) };
  } else if (command.kind === 'presentation.deleteTableColumn') {
    if (columns.length <= 1) throw new Error('PPTX table must retain at least one column');
    const index = tableMemberIndex(command.columnId, previousTable.id, 'column', columns.length);
    ranges = ranges.flatMap((range) => {
      if (index < range.left) return [{ ...range, left: range.left - 1 }];
      if (index >= range.left + range.width) return [range];
      if (range.width === 1) return [];
      return [{ ...range, width: range.width - 1, promote: index === range.left }];
    });
    const recipientIndex = index > 0 ? index - 1 : 1;
    const recipient = tableItem(columns, recipientIndex);
    columns[recipientIndex] = Object.freeze({
      ...recipient,
      width: positiveSafeInteger(recipient.width, 'table column width')
        + positiveSafeInteger(tableItem(columns, index).width, 'table column width'),
    });
    columns.splice(index, 1);
    rows = rows.map((row) => Object.freeze({
      ...row,
      cells: Object.freeze(row.cells.filter((_: unknown, cellIndex: number) => cellIndex !== index)),
    }));
    rows = promoteMergeOrigins(rows, ranges);
    structuralChange = { kind: 'delete', collection: 'columns', position: index };
  } else if (command.kind === 'presentation.mergeTableCells') {
    const start = tableCellPosition(command.startCellId, previousTable);
    const end = tableCellPosition(command.endCellId, previousTable);
    const top = Math.min(start.row, end.row);
    const left = Math.min(start.column, end.column);
    const height = Math.abs(start.row - end.row) + 1;
    const width = Math.abs(start.column - end.column) + 1;
    if (height === 1 && width === 1) throw new Error('PPTX table merge must include at least two cells');
    for (let row = top; row < top + height; row += 1) {
      for (let column = left; column < left + width; column += 1) {
        if (cellIsMerged(tableItem(tableItem(rows, row).cells, column))) {
          throw new Error('PPTX table merge range overlaps an existing merged cell');
        }
      }
    }
    const originRow = tableItem(rows, top);
    const origin = tableItem(originRow.cells, left);
    const donors = rows.slice(top, top + height).flatMap(row => row.cells.slice(left, left + width));
    const content = donors.filter(cell => {
      const body = cell.textBody?.paragraphs ?? [];
      return body.some((paragraph) => paragraph.text || paragraph.runs?.some(run => run.field || run.fieldType || run.break || run.math));
    });
    const paragraphs = content.flatMap(cell => cell.textBody?.paragraphs ?? []).map(mergedParagraph);
    if (paragraphs.length) {
      const cells = [...originRow.cells];
      cells[left] = withTableCellText(origin, Object.freeze(paragraphs));
      rows[top] = Object.freeze({ ...originRow, cells: Object.freeze(cells) });
      mergedText = Object.freeze({ row: top, column: left,
        donors: Object.freeze(content.map(({ row, column }) => Object.freeze({ row, column }))),
      });
    }
    ranges = [...ranges, { top, left, height, width, origin: tableItem(tableItem(rows, top).cells, left) }];
    structuralChange = { kind: 'merge', top, left, height, width };
  } else {
    const origin = tableCellPosition(command.cellId, previousTable);
    const cell = tableItem(tableItem(rows, origin.row).cells, origin.column);
    if (cell.horizontalMerge === true || cell.verticalMerge === true) {
      throw new Error('PPTX table split requires the top-left origin cell of a merged range');
    }
    const rangeIndex = ranges.findIndex(({ top, left }) => top === origin.row && left === origin.column);
    if (rangeIndex < 0) {
      return subdivideCell(ast, context, command, origin, ranges, allocateTrack);
    }
    if (command.rows !== undefined || command.columns !== undefined) {
      throw new Error('Unmerge the PPTX table range before subdividing one cell');
    }
    const range = tableItem(ranges.splice(rangeIndex, 1), 0);
    structuralChange = { kind: 'split', top: range.top, left: range.left, height: range.height, width: range.width };
  }

  const clearedCells: Position[] = [];
  const table = normalizeTable(previousTable, rows, columns, ranges, clearedCells);
  const promotions = Object.freeze(ranges.flatMap(({ top, left, origin, promote }) =>
    promote && origin ? [Object.freeze({ row: top, column: left, fromRow: origin.row, fromColumn: origin.column })] : []));
  const delta = pptxTableGridDelta(context.slide.id, table, omitUndefined({ mergedText, promotions, clearedCells: Object.freeze(clearedCells),
    gridChange: 'position' in structuralChange ? Object.freeze({ ...structuralChange }) : undefined,
    mergeChanged: true,
    frameHeight: table.bounds.height === previousTable.bounds.height ? undefined : table.bounds.height,
  }));
  return tableChange(ast, context, table, command, structuralChange, previousTable, [...ast.tableEdits, delta]);
}

// Splitting one ordinary cell refines the native tracks. Every other cell
// that crossed a refined track must retain its previous visual rectangle.
function subdivideCell(ast: PresentationSnapshot, context: TableContext, command: PresentationEdit, origin: Position, ranges: TableRange[], allocateTrack: typeof allocatePptxTableTrackId) {
  const { table, slide } = context;
  const { rows: height = 1, columns: width = 2 } = command;
  if (![height, width].every(n => Number.isSafeInteger(n) && n >= 1 && n <= 100)
      || (height === 1 && width === 1)) throw new RangeError('PPTX split needs 1–100 rows and columns and at least two cells');
  if ((table.rows.length + height - 1) * (table.columns.length + width - 1) > 1_000_000) {
    throw new RangeError('The resulting PPTX table grid is too large');
  }
  const changes: TrackChange[] = [];
  function refine<T extends { nativeId?: number }>(tracks: readonly T[], collection: TrackCollection, index: number, count: number,
    measure: (track: T) => number, resize: (track: T, size: number) => T, copy: (track: T, id: number | undefined) => T) {
    if (count > 1) tracks = identifyTracks(tracks);
    const template = tableItem(tracks, index);
    const total = positiveSafeInteger(measure(template), 'table track size');
    if (total < count) throw new RangeError('PPTX table track is too small to subdivide');
    const trackIds = tracks.map(track => track.nativeId);
    const result = tracks.slice();
    for (let n = 0; n < count; n++) {
      const size = Math.floor(total / count) + (n < total % count ? 1 : 0);
      if (n === 0) {
        result[index] = resize(template, size);
        continue;
      }
      const nativeTrackId = allocateTrack(trackIds);
      trackIds.push(nativeTrackId);
      const clone = copy(template, nativeTrackId);
      result.splice(index + n, 0, resize(clone, size));
      changes.push({ kind: 'insert', collection, position: index + n, template: index, ...optionalField('nativeTrackId', nativeTrackId) });
    }
    return result;
  }
  const { row, column } = origin;
  const columns = refine(table.columns, 'columns', column, width, track => track.width,
    (track, width) => ({ ...track, width }), (track, nativeId) => (omitUndefined({ ...track, nativeId })));
  const rows = refine(table.rows, 'rows', row, height, track => track.height,
    (track, height) => ({ ...track, height }), blankRow).map(track => {
    const cells = [...track.cells];
    for (let n = 1; n < width; n++) cells.splice(column + n, 0, blankCell(tableItem(track.cells,column)));
    return { ...track, cells };
  });
  const span = (start: number, extent: number, axis: number, count: number) => extent + (start <= axis && axis < start + extent ? count - 1 : 0);
  const adjusted: TableRange[] = ranges.map(r => ({
    ...r, top: r.top > row ? r.top + height - 1 : r.top, left: r.left > column ? r.left + width - 1 : r.left,
    height: span(r.top, r.height, row, height), width: span(r.left, r.width, column, width),
  }));
  for (const track of table.rows) for (const cell of track.cells) {
    if (cell.row === row && cell.column === column || continuingCell(cell)
        || cell.rowSpan > 1 || cell.columnSpan > 1) continue;
    if (cell.row === row && height > 1) adjusted.push({ top: row, height, width: 1,
      left: cell.column > column ? cell.column + width - 1 : cell.column });
    if (cell.column === column && width > 1) adjusted.push({ left: column, width, height: 1,
      top: cell.row > row ? cell.row + height - 1 : cell.row });
  }
  const clearedCells: Position[] = [];
  const revised = normalizeTable(table, rows, columns, adjusted, clearedCells);
  const delta = pptxTableGridDelta(slide.id, revised, { gridChanges: changes, mergeChanged: true, clearedCells });
  return tableChange(ast, context, revised, command, { kind: 'split', top: row, left: column, height, width },
    table, [...ast.tableEdits, delta]);
}

function distributeTracks(ast: PresentationSnapshot, command: PresentationEdit, context: TableContext) {
  const isRow = command.kind === 'presentation.distributeTableRows';
  const collection = isRow ? 'rows' : 'columns';
  const axis = isRow ? 'row' : 'column';
  const field = isRow ? 'height' : 'width';
  const members = context.table[collection];
  const first = tableMemberIndex(command.startId, context.table.id, axis, members.length);
  const last = tableMemberIndex(command.endId, context.table.id, axis, members.length);
  const start = Math.min(first, last), end = Math.max(first, last);
  const sizes = members.slice(start, end + 1).map(member => 'height' in member ? member.height : member.width);
  const next = distributePptxTableTracks(sizes);
  if (sizes.every((size: number, index: number) => size === next[index])) {
    return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
  }
  const resize = <T>(tracks: readonly T[], apply: (track: T, size: number) => T) => Object.freeze(tracks.map((track, index) =>
    index < start || index > end || sizes[index - start] === next[index - start] ? track :
      Object.freeze(apply(track, tableItem(next, index - start)))));
  const updated = isRow ? { rows: resize(context.table.rows, (track, height) => ({ ...track, height })) }
    : { columns: resize(context.table.columns, (track, width) => ({ ...track, width })) };
  const table = Object.freeze({ ...context.table, ...updated, meta: dirtyNodeMeta(context.table.meta) });
  return tableChange(ast, context, table, command, { kind: 'property', collection, property: field, before: sizes, after: next },
    context.table, [...ast.tableEdits, pptxTableGridDelta(context.slide.id, table)]);
}

export function pptxTableGridDelta(slideId: string, table: PresentationTable, markup: TableGridMarkup = {}) {
  return Object.freeze({ kind: 'writeTableGrid', slideId, shapeId: table.id, table, ...markup });
}

export function withPptxSlideTable(slide: PresentationSlide, table: PresentationDrawing) {
  return {
    ...slide,
    elements: replaceTable(slide.elements, table),
    directElements: replaceTable(slide.directElements ?? slide.elements, table),
  };
}

function restoreSnapshot(ast: PresentationSnapshot, command: PresentationEdit) {
  const context = tableContext(ast, command.slideId, command.shapeId);
  if (!command.table || command.table.type !== 'table' || command.table.id !== context.table.id
    || !isList(command.tableEdits)) {
    throw new TypeError('PPTX table structure snapshot is invalid');
  }
  return tableChange(ast, context, command.table, undefined, {
    kind: 'restore', collection: 'table',
  }, context.table, command.tableEdits, command.inverse);
}

function tableChange(ast: PresentationSnapshot, context: TableContext, table: PresentationDrawing, command: PresentationEdit | undefined, structuralChange: TableChange, previousTable: PresentationTable, tableEdits: PresentationSnapshot['tableEdits'], inverse?: PresentationEdit) {
  const slides = [...ast.presentation.slides];
  slides[context.slideIndex] = Object.freeze({
    ...withPptxSlideTable(context.slide, table), meta: dirtyNodeMeta(context.slide.meta),
  });
  const rootMeta = dirtyNodeMeta(ast.meta);
  const nodeId = `pptx:shape:${context.slide.id}:${table.id}`;
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, ['tableStructure']),
      tableEdits: Object.freeze([...tableEdits]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ ...structuralChange, nodeId })]),
    inverse: Object.freeze(inverse ?? {
      kind: 'presentation.restoreTableStructureSnapshot',
      slideId: context.slide.id,
      shapeId: table.id,
      table: previousTable,
      tableEdits: ast.tableEdits,
      ...optionalField('inverse', command),
    }),
  });
}

function normalizeTable(table: PresentationTable, rows: PresentationTable['rows'], columns: PresentationTable['columns'], ranges: TableRange[], clearedCells: Position[]) {
  const normalizedColumns = columns.map((column, index: number) => ({
    ...column, id: `${table.id}:column:${index}`, index,
  }));
  const normalizedRows = rows.map((row, rowIndex: number) => ({
    ...row,
    id: `${table.id}:row:${rowIndex}`,
    index: rowIndex,
    cells: row.cells.map((cell, columnIndex: number) => resetMergeState({
      ...cell,
      id: `${table.id}:cell:${rowIndex}:${columnIndex}`,
      row: rowIndex,
      column: columnIndex,
    })),
  }));
  const occupied = normalizedRows.map((row) => row.cells.map(() => false));
  for (const range of ranges) {
    if (range.height < 1 || range.width < 1 || range.top < 0 || range.left < 0
      || range.top + range.height > normalizedRows.length
      || range.left + range.width > normalizedColumns.length) {
      throw new Error('PPTX table merge span is invalid after structure editing');
    }
    for (let row = range.top; row < range.top + range.height; row += 1) {
      for (let column = range.left; column < range.left + range.width; column += 1) {
        if (tableItem(occupied,row)[column]) throw new Error('PPTX table merge ranges overlap after structure editing');
        tableItem(occupied,row)[column] = true;
        const cell = tableItem(tableItem(normalizedRows,row).cells,column);
        const clear = (row !== range.top || column !== range.left) && !continuingCell(tableItem(tableItem(rows,row).cells,column));
        if (clear) clearedCells.push(Object.freeze({ row, column }));
        tableItem(normalizedRows,row).cells[column] = {
          ...(clear ? blankCell(cell) : cell),
          rowSpan: row === range.top ? range.height : 1,
          columnSpan: column === range.left ? range.width : 1,
          ...(column > range.left ? { horizontalMerge: true } : {}),
          ...(row > range.top ? { verticalMerge: true } : {}),
        };
      }
    }
  }
  const bounds = rows.length === table.rows.length ? table.bounds : Object.freeze({
    ...table.bounds,
    height: resizedPptxTableHeight(table.bounds.height, table.rows.reduce((sum, row) => sum + row.height, 0),
      rows.reduce((sum, row) => sum + row.height, 0)),
  });
  return Object.freeze({
    ...table, bounds,
    rows: Object.freeze(normalizedRows.map((row) => Object.freeze({
      ...row, cells: Object.freeze(row.cells.map(cell => Object.freeze(cell))),
    }))),
    columns: Object.freeze(normalizedColumns.map((column) => Object.freeze(column))),
    meta: dirtyNodeMeta(table.meta),
  });
}

function tableMergeRanges(table: PresentationTable) {
  if (table.rows.length === 0 || table.columns.length === 0
    || table.rows.some(row => row.cells.length !== table.columns.length)) {
    throw new Error('PPTX table grid and row cell counts are inconsistent');
  }
  const ranges: { top: number; left: number; height: number; width: number; origin: PresentationCell }[] = [];
  for (let row = 0; row < table.rows.length; row += 1) {
    for (let column = 0; column < table.columns.length; column += 1) {
      const cell = tableItem(tableItem(table.rows,row).cells,column);
      const height = cell.rowSpan ?? 1;
      const width = cell.columnSpan ?? 1;
      if (cell.horizontalMerge === true || cell.verticalMerge === true || (height === 1 && width === 1)) continue;
      if (!Number.isSafeInteger(height) || !Number.isSafeInteger(width) || height < 1 || width < 1
        || row + height > table.rows.length || column + width > table.columns.length) {
        throw new Error('PPTX table merge span is invalid');
      }
      ranges.push({ top: row, left: column, height, width, origin: cell });
    }
  }
  for (const row of table.rows) if (row.cells.length !== table.columns.length) {
    throw new Error('PPTX table row does not match the grid: ' + row.id);
  }
  const occupied = table.rows.map(row => row.cells.map(() => false));
  for (const range of ranges) {
    for (let row = range.top; row < range.top + range.height; row += 1) {
      for (let column = range.left; column < range.left + range.width; column += 1) {
        if (tableItem(occupied,row)[column]) throw new Error('PPTX table merge ranges overlap: ' + tableItem(tableItem(table.rows,row).cells,column).id);
        tableItem(occupied,row)[column] = true;
        if (row === range.top && column === range.left) continue;
        const cell = tableItem(tableItem(table.rows,row).cells,column);
        if ((column > range.left) !== (cell.horizontalMerge === true)
          || (row > range.top) !== (cell.verticalMerge === true)) {
          throw new Error('PPTX table merge continuation is inconsistent: ' + cell.id);
        }
      }
    }
  }
  for (let row = 0; row < table.rows.length; row += 1) {
    for (let column = 0; column < table.columns.length; column += 1) {
      const cell = tableItem(tableItem(table.rows,row).cells,column);
      if (!tableItem(occupied,row)[column] && (cell.horizontalMerge === true || cell.verticalMerge === true)) {
        throw new Error('PPTX table merge continuation has no origin');
      }
    }
  }
  return ranges;
}

function promoteMergeOrigins(rows: PresentationRow[], ranges: TableRange[]) {
  const output = rows.map((row) => ({ ...row, cells: [...row.cells] }));
  for (const range of ranges.filter(({ promote }) => promote)) {
    if (!range.origin || !output[range.top]?.cells[range.left]) throw new Error('PPTX table promoted merge origin is outside the table');
    tableItem(output,range.top).cells[range.left] = range.origin;
  }
  return output.map((row) => Object.freeze({ ...row, cells: Object.freeze(row.cells) }));
}

function blankRow(row: PresentationRow, nativeId: number | undefined) {
  return Object.freeze(omitUndefined({ ...row, nativeId, cells: Object.freeze(row.cells.map(blankCell)) }));
}

// Paragraph and equation IDs are local to the destination text body.
function mergedParagraph(paragraph: PresentationParagraph, index: number) {
  const id = 'paragraph:' + index;
  if (paragraph.id === id) return paragraph;
  const runs = paragraph.runs.some(run => run.math) ? Object.freeze(paragraph.runs.map(run => {
    if (!run.math) return run;
    const key = id + ':math:' + run.math.ordinal;
    return Object.freeze({ ...run, id: key, math: Object.freeze({ ...run.math, id: key }) });
  })) : paragraph.runs;
  return Object.freeze({ ...paragraph, id, runs });
}

const emptyProperties = Object.freeze({});

export function withTableCellText(cell: PresentationCell, paragraphs: readonly PresentationParagraph[]) {
  const text = paragraphs.map(paragraph => paragraph.text).join('\n');
  return Object.freeze({ ...cell, text,
    textBody: Object.freeze({ properties: emptyProperties, ...cell.textBody, text, paragraphs }),
  });
}

export function plainTableParagraphs(text: string) {
  return Object.freeze([Object.freeze({
    id: 'paragraph:0', level: 0, alignment: 'left', text,
    runs: Object.freeze([Object.freeze({ id: 'run:0', text })]),
    endParagraphRunProperties: emptyProperties,
  })]);
}

const blankParagraphs = plainTableParagraphs('');

function blankCell(cell: PresentationCell) {
  return cell.textBody?.properties ? withTableCellText(cell, blankParagraphs) : cell;
}

function resetMergeState(cell: PresentationCell) {
  const { horizontalMerge, verticalMerge, ...rest } = cell;
  return { ...rest, rowSpan: 1, columnSpan: 1 };
}

function cellIsMerged(cell: PresentationCell) {
  return (cell.rowSpan ?? 1) !== 1 || (cell.columnSpan ?? 1) !== 1 || continuingCell(cell);
}

function continuingCell(cell: PresentationCell) {
  return cell.horizontalMerge === true || cell.verticalMerge === true;
}

function tableContext(ast: PresentationSnapshot, slideId: string | undefined, shapeId: string | undefined) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${slideId}`);
  const slide = tableItem(ast.presentation.slides,slideIndex);
  const table = findElement(slide.elements, shapeId);
  if (!table) throw new Error(`PPTX shape was not found: ${shapeId}`);
  if (!isPresentationTable(table)) throw new TypeError(`PPTX shape is not a table: ${shapeId}`);
  return { slideIndex, slide, table };
}

function tableMemberIndex(value: string | undefined, shapeId: string, kind: string, length: number) {
  const prefix = `${shapeId}:${kind}:`;
  const index = typeof value === 'string' && value.startsWith(prefix)
    ? Number(value.slice(prefix.length)) : Number.NaN;
  if (!Number.isSafeInteger(index) || index < 0 || index >= length || value !== prefix + index) {
    throw new Error(`PPTX table ${kind} was not found: ${value}`);
  }
  return index;
}

function tableCellPosition(value: string | undefined, table: PresentationTable) {
  const prefix = `${table.id}:cell:`;
  const parts = typeof value === 'string' && value.startsWith(prefix)
    ? value.slice(prefix.length).split(':') : [];
  const row = Number(parts.length === 2 ? parts[0] : Number.NaN);
  const column = Number(parts.length === 2 ? parts[1] : Number.NaN);
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || !table.rows[row]?.cells[column]) {
    throw new Error(`PPTX table cell was not found: ${value}`);
  }
  return { row, column };
}

function insertionPosition(value: string | number | undefined) {
  if (value !== 'before' && value !== 'after') {
    throw new TypeError(`PPTX table insertion position is invalid: ${value}`);
  }
  return value;
}

function positiveSafeInteger(value: number, name: string) {
  if (!Number.isSafeInteger(value) || value <= 0) throw new TypeError(`PPTX ${name} must be a positive safe integer`);
  return value;
}

function findElement(elements: readonly PresentationDrawing[], shapeId: string | undefined): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
}

function replaceTable(elements: readonly PresentationDrawing[], table: PresentationDrawing): readonly PresentationDrawing[] {
  const next = elements.map((element) => {
    if (element.id === table.id) return table;
    if (!element.children) return element;
    const children = replaceTable(element.children, table);
    return children === element.children ? element : Object.freeze({ ...element, children });
  });
  return next.every((element, index) => element === elements[index]) ? elements : Object.freeze(next);
}

function addDirtyFields(current: PresentationSnapshot['dirtyFields'], nodeId: string, fields: string[]) {
  return Object.freeze({
    ...current,
    [nodeId]: Object.freeze([...new Set([...(current[nodeId] ?? []), ...fields])]),
  });
}

function dirtyNodeMeta(meta: ReturnType<typeof createNodeMeta> | undefined) {
  if (!meta) throw new Error('Missing table metadata');
  if (meta?.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}
