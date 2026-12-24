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
import { isList, itemAt } from '@mokrew/contracts/field-values';
const transitionalTableUri = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const strictTableUri = 'http://purl.oclc.org/ooxml/drawingml/table';
const defaultTableStyle = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';

type Bounds = Readonly<{ x: number; y: number; width: number; height: number }>;

export function createPptxTableShape(
  id: string, name: string, bounds: Bounds, rows: unknown, columns: unknown, cells: unknown, strict: boolean,
  headerFill?: Readonly<{kind:'solid';scheme:string;color:string}>,
) {
  const rowCount = trackCount(rows, 'rows');
  const columnCount = trackCount(columns, 'columns');
  if (bounds.width < columnCount) throw new RangeError('PPTX table width must provide at least one EMU per column');
  if (bounds.height < rowCount) throw new RangeError('PPTX table height must provide at least one EMU per row');
  const values = validateCells(cells, rowCount, columnCount);
  const widths = distribute(bounds.width, columnCount);
  const heights = distribute(bounds.height, rowCount);
  return Object.freeze({
    id, name, bounds, type: 'table' as const, transformExplicit: true,
    graphicUri: strict ? strictTableUri : transitionalTableUri,
    styleId: defaultTableStyle, firstRow: true, bandedRows: true, firstColumn: false,
    lastRow: false, lastColumn: false, bandedColumns: false, rightToLeft: false,
    columns: Object.freeze(widths.map((width, index) => Object.freeze({ id: `${id}:column:${index}`, index, width }))),
    rows: Object.freeze(heights.map((height, row) => Object.freeze({
      id: `${id}:row:${row}`, index: row, height,
      cells: Object.freeze(itemAt(values, row).map((text, column) => Object.freeze({
        id: `${id}:cell:${row}:${column}`, row, column, text, rowSpan: 1, columnSpan: 1,
        ...(row===0 && headerFill ? {fill:headerFill} : {}),
        textBody: Object.freeze({
          text, properties: Object.freeze({}), paragraphs: Object.freeze([Object.freeze({
            id: 'paragraph:0', level: 0, alignment: 'left', text,
            runs: Object.freeze(text ? [Object.freeze({ id: 'run:0', text })] : []),
          })]),
        }),
      }))),
    }))),
  });
}

function validateCells(value: unknown, rows: number, columns: number): string[][] {
  if (value === undefined) return Array.from({ length: rows }, () => Array<string>(columns).fill(''));
  if (!isList(value) || value.length !== rows) {
    throw new TypeError(`PPTX table cells must contain exactly ${rows} rows`);
  }
  return Array.from(value, (row: unknown, rowIndex) => {
    if (!isList(row) || row.length !== columns) {
      throw new TypeError(`PPTX table cells row ${rowIndex} must contain exactly ${columns} columns`);
    }
    return Array.from(row, (cell: unknown, columnIndex) => {
      if (typeof cell !== 'string') throw new TypeError(`PPTX table cell ${rowIndex}:${columnIndex} must be a string`);
      return cell;
    });
  });
}

function distribute(total: number, count: number) {
  const base = Math.floor(total / count);
  const remainder = total - base * count;
  return Array.from({ length: count }, (_, index) => base + (index < remainder ? 1 : 0));
}

function trackCount(value: unknown, field: string) {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value <= 0) {
    throw new TypeError(`PPTX table ${field} must be a positive safe integer`);
  }
  return value;
}
