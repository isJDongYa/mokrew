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
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { isPresentationTable, type PresentationCell, type PresentationRow, type PresentationDrawing } from '../presentationTypes.js';
import type { PresentationEdit, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { tableItem, plainTableParagraphs, withPptxSlideTable, withTableCellText } from './tableStructure.js';

export function pastePptxAstTableRange(ast: PresentationSnapshot, command: PresentationEdit) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }: { id: string }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = tableItem(ast.presentation.slides,slideIndex);
  const table = findElement(slide.elements, command.shapeId);
  if (!table || !isPresentationTable(table)) throw new TypeError(`PPTX shape is not a table: ${command.shapeId}`);
  const values = validateValues(command.values);
  const start = tableCellPosition(command.startCellId, table.id, table.rows);
  if (start.row + values.length > table.rows.length
    || start.column + itemAt(values, 0).length > table.columns.length) {
    throw new RangeError('PPTX pasted table range is outside the table');
  }
  const targets: { cell: PresentationCell; row: number; column: number; value: string }[] = [];
  for (const [rowOffset, rowValues] of values.entries()) {
    for (const [columnOffset, value] of rowValues.entries()) {
      const cell = tableItem(tableItem(table.rows,start.row + rowOffset).cells,start.column + columnOffset);
      if (isMergedCell(cell)) throw new Error(`PPTX pasted table range contains merged cell: ${cell.id}`);
      if (paragraphsOwnRelationships(cell.textBody?.paragraphs ?? [])) return undefined;
      targets.push({ cell, row: start.row + rowOffset, column: start.column + columnOffset, value });
    }
  }
  if (targets.every(({ cell, value }) => cell.text === value)) return noChange(ast);
  const targetById = new Map(targets.map((target) => [target.cell.id, target]));
  const rows = Object.freeze(table.rows.map(row => Object.freeze({
    ...row,
    cells: Object.freeze(row.cells.map((cell: PresentationCell) => {
      const target = targetById.get(cell.id);
      if (!target) return cell;
      const paragraphs = plainTextParagraphs(cell.textBody?.paragraphs ?? [], target.value);
      return withTableCellText(cell, paragraphs);
    })),
  })));
  const nodeId = `pptx:shape:${slide.id}:${table.id}`;
  const slides = [...ast.presentation.slides];
  const nextTable = Object.freeze({ ...table, rows, meta: dirtyNodeMeta(table.meta) });
  slides[slideIndex] = Object.freeze({ ...withPptxSlideTable(slide, nextTable), meta: dirtyNodeMeta(slide.meta) });
  const fields = targets.map(({ cell }) => `tableCell:${cell.id}`);
  const rootMeta = dirtyNodeMeta(ast.meta);
  const previousValues = values.map((row, rowOffset) => row.map((_, columnOffset) =>
    tableItem(tableItem(table.rows,start.row + rowOffset).cells,start.column + columnOffset).text));
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: Object.freeze(slides) }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
      dirtyFields: addDirtyFields(ast.dirtyFields, nodeId, fields),
      tableEdits: Object.freeze([...ast.tableEdits, Object.freeze({
        ...command,
        values: Object.freeze(values.map((row) => Object.freeze([...row]))),
      })]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId, ...targets.map(({ cell }) => `${nodeId}:cell:${cell.id}`)]),
    structuralChanges: Object.freeze(targets.map(({ cell, value }) => Object.freeze({
      kind: 'property', nodeId: `${nodeId}:cell:${cell.id}`, property: 'text', before: cell.text, after: value,
    }))),
    inverse: Object.freeze({
      kind: 'presentation.pasteTableRange',
      slideId: slide.id,
      shapeId: table.id,
      ...optionalField('startCellId', command.startCellId),
      values: Object.freeze(previousValues.map((row) => Object.freeze(row))),
    }),
  });
}

function validateValues(value: PresentationEdit['values']) {
  if (!isList(value) || value.length === 0 || value.length > 1_000) {
    throw new TypeError('PPTX pasted table values must be a non-empty matrix with at most 1000 rows');
  }
  let width: number | undefined;
  let characters = 0;
  return value.map((row: readonly string[], rowIndex) => {
    if (!isList(row) || row.length === 0 || row.length > 1_000) {
      throw new TypeError(`PPTX pasted table row ${rowIndex} is invalid`);
    }
    if (width === undefined) width = row.length;
    else if (row.length !== width) throw new TypeError('PPTX pasted table values must be rectangular');
    return row.map((cell: string, columnIndex) => {
      if (typeof cell !== 'string') throw new TypeError(`PPTX pasted table value ${rowIndex}:${columnIndex} must be text`);
      characters += cell.length;
      if (characters > 1_000_000) throw new RangeError('PPTX pasted table values exceed 1000000 characters');
      return cell;
    });
  });
}

function tableCellPosition(value: string | undefined, shapeId: string, rows: readonly PresentationRow[]) {
  const prefix = `${shapeId}:cell:`;
  const parts = typeof value === 'string' && value.startsWith(prefix)
    ? value.slice(prefix.length).split(':')
    : [];
  const row = Number(parts.length === 2 ? parts[0] : Number.NaN);
  const column = Number(parts.length === 2 ? parts[1] : Number.NaN);
  if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || !rows[row]?.cells[column]) {
    throw new Error(`PPTX table cell was not found: ${value}`);
  }
  return { row, column };
}

function isMergedCell(cell: PresentationCell) {
  return cell.rowSpan !== 1 || cell.columnSpan !== 1
    || cell.horizontalMerge === true || cell.verticalMerge === true;
}

function plainTextParagraphs(paragraphs: readonly import('../presentation/drawingModel.js').PresentationParagraph[], value: string) {
  const runCount = paragraphs.reduce((count: number, paragraph) => count + paragraph.runs.length, 0);
  if (runCount === 0) {
    const fresh = plainTableParagraphs(value);
    if (!paragraphs.length) return fresh;
    const first = Object.freeze({ ...paragraphs[0], text: value, runs: itemAt(fresh, 0).runs });
    return Object.freeze([first, ...paragraphs.slice(1)]);
  }
  let runIndex = 0;
  let offset = 0;
  return Object.freeze(paragraphs.map((paragraph) => {
    const runs = Object.freeze(paragraph.runs.map(run => {
      const take = runIndex === runCount - 1
        ? value.length - offset
        : Math.min(run.text.length, value.length - offset);
      const text = value.slice(offset, offset + Math.max(0, take));
      offset += Math.max(0, take);
      runIndex += 1;
      return Object.freeze({ ...run, text });
    }));
    return Object.freeze({ ...paragraph, runs, text: runs.map(({ text }) => text).join('') });
  }));
}

function paragraphsOwnRelationships(paragraphs: readonly import('../presentation/drawingModel.js').PresentationParagraph[]) {
  return paragraphs.some((paragraph) => paragraph?.bullet?.kind === 'picture'
    || paragraph?.runs?.some(run => run?.hyperlink !== undefined));
}

function findElement(elements: readonly PresentationDrawing[], shapeId: string | undefined): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === shapeId) return element;
    const nested = findElement(element.children ?? [], shapeId);
    if (nested) return nested;
  }
  return undefined;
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

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
