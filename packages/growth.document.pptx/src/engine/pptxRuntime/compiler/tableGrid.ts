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
import type { TableGridMarkup, TrackChange } from '../ast/tableStructure.js';
import { tableItem } from '../ast/tableStructure.js';
import type { PresentationCell, PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { clearTableCell, tableCellMatrix, writePptxMergedCellParagraphs } from '../presentation/editorImagesTables.js';
import { attribute, elementChildren, firstChild, firstDescendant, removeNode, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';
import { preparePptxTableTrackClone, writePptxTableTrackId } from '../presentation/tableTracks.js';

export function writePptxTableGrid(entries: Map<string, Uint8Array>, edit: PresentationEdit) {
  const { slideId, shapeId, table, gridChange, mergedText, promotions, clearedCells, mergeChanged, frameHeight } = edit;
  if (!table) throw new TypeError('Missing PPTX table grid');
  const context = slideEditContext(entries, slideId);
  const frame = requiredShape(context.slideRoot, shapeId);
  const native = firstDescendant(frame, 'tbl');
  if (frame.name.localName !== 'graphicFrame' || !native) throw new Error(`PPTX shape is not a table: ${shapeId}`);
  const { profile } = context.inspection;
  const grid = firstChild(native, 'tblGrid');
  for (const change of edit.gridChanges ?? []) changeTrackMarkup(native, grid, change, [], profile);
  if (gridChange) changeTrackMarkup(native, grid, gridChange, promotions ?? [], profile);
  const rows = elementChildren(native, 'tr');
  const columns = elementChildren(grid, 'gridCol');
  if (rows.length !== table.rows.length || columns.length !== table.columns.length) {
    throw new Error(`PPTX table grid does not match its AST: ${shapeId}`);
  }
  for (const [index, row] of rows.entries()) {
    writeSize(row, 'h', tableItem(table.rows,index).height);
    writePptxTableTrackId(row, 'row', tableItem(table.rows,index).nativeId);
  }
  for (const [index, column] of columns.entries()) {
    writeSize(column, 'w', tableItem(table.columns,index).width);
    writePptxTableTrackId(column, 'column', tableItem(table.columns,index).nativeId);
  }

  if (mergeChanged) {
    const matrix = tableCellMatrix(native);
    if (mergedText) writePptxMergedCellParagraphs(native, matrix, mergedText, profile);
    for (const { row, column } of clearedCells ?? []) clearTableCell(itemAt(matrix, row)[column], profile);
    for (const row of table.rows) for (const cell of row.cells) writeMerge(itemAt(matrix, cell.row)[cell.column], cell);
  }
  if (frameHeight !== undefined) {
    const extent = firstChild(firstChild(frame, 'xfrm'), 'ext');
    if (!extent) throw new Error('PPTX table has no frame extent');
    writeSize(extent, 'cy', frameHeight);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function changeTrackMarkup(table: OoxmlXmlElement, grid: OoxmlXmlElement | undefined, change: TrackChange, promotions: NonNullable<TableGridMarkup['promotions']>, profile: PresentationNamespaces) {
  const previousRows = elementChildren(table, 'tr');
  const previousCells = tableCellMatrix(table);
  const { collection, kind, position, template, nativeTrackId } = change;
  const rowChange = collection === 'rows';
  const container = rowChange ? table : grid;
  const tracks = rowChange ? previousRows : elementChildren(grid, 'gridCol');
  if (kind === 'move') {
    const source = tableItem(tracks,template);
    removeNode(container, source);
    insertAt(container, tracks.filter(track => track !== source), position, source);
    return;
  }
  if (kind === 'insert' || kind === 'duplicate') {
    const clone = cloneOoxmlNode(tableItem(tracks,template));
    preparePptxTableTrackClone(clone, tracks, rowChange ? 'row' : 'column', nativeTrackId);
    insertAt(container, tracks, position, clone);
    if (kind === 'duplicate') return;
    if (rowChange) {
      for (const cell of elementChildren(clone, 'tc')) clearTableCell(cell, profile);
    } else {
      for (const [row, cells] of previousCells.entries()) {
        const cell = cloneOoxmlNode(tableItem(cells,template));
        clearTableCell(cell, profile);
        insertAt(previousRows[row], cells, position, cell);
      }
    }
    return;
  }

  if (kind !== 'delete') throw new Error('Unknown PPTX table track change');
  removeNode(container, tracks[position]);
  if (!rowChange) {
    for (const [row, cells] of previousCells.entries()) removeNode(previousRows[row], cells[position]);
  }
  const rows = elementChildren(table, 'tr');
  const cells = tableCellMatrix(table);
  for (const { row, column, fromRow, fromColumn } of promotions) {
    const target = itemAt(itemAt(cells, row), column);
    itemAt(rows, row).children.splice(itemAt(rows, row).children.indexOf(target), 1, cloneOoxmlNode(itemAt(itemAt(previousCells, fromRow), fromColumn)));
  }
}

function insertAt(container: OoxmlXmlElement | undefined, siblings: OoxmlXmlElement[], position: number, node: OoxmlXmlElement | undefined) {
  if (!container || !node) throw new Error('PPTX table insertion has no target row or track');
  const insertion = position === siblings.length
    ? container.children.indexOf(itemAt(siblings, position - 1)) + 1
    : container.children.indexOf(itemAt(siblings, position));
  container.children.splice(insertion, 0, node);
}

function writeSize(node: OoxmlXmlElement, name: string, value: number) {
  if (Number(attribute(node, name)) !== value) setOoxmlAttribute(node, ooxmlName('', name, ''), String(value));
}

function writeMerge(markup: OoxmlXmlElement | undefined, cell: PresentationCell) {
  if (!markup) throw new Error('Missing PPTX table cell at row ' + cell.row + ', column ' + cell.column);
  for (const [name, value] of [['rowSpan', cell.rowSpan ?? 1], ['gridSpan', cell.columnSpan ?? 1]] as const) {
    if (Number(attribute(markup, name) ?? 1) !== value) {
      setOoxmlAttribute(markup, ooxmlName('', name, ''), value > 1 ? String(value) : undefined);
    }
  }
  for (const [name, merged] of [['hMerge', cell.horizontalMerge === true], ['vMerge', cell.verticalMerge === true]] as const) {
    const current = ['1', 'true'].includes(attribute(markup, name) ?? '');
    if (current !== merged) setOoxmlAttribute(markup, ooxmlName('', name, ''), merged ? '1' : undefined);
  }
}
