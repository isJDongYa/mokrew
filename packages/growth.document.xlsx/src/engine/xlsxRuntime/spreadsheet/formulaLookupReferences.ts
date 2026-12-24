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
import { formatXlsxCellReference, MAX_XLSX_COLUMN, MAX_XLSX_ROW } from './cellReference.js';

type Cell = { row: number; column: number };

export function xlsxLookupCoordinate(value: number, maximum: number): boolean {
  return Number.isInteger(value) && value >= 1 && value <= maximum;
}

function columnName(column: number): string {
  return formatXlsxCellReference({ row: 1, column }).slice(0, -1);
}

export function xlsxAddress(row: number, column: number, mode: number, a1Style: boolean, sheet: string): string | undefined {
  if (!xlsxLookupCoordinate(row, MAX_XLSX_ROW) || !xlsxLookupCoordinate(column, MAX_XLSX_COLUMN) || mode < 1 || mode > 4) return;
  const absoluteRow = mode === 1 || mode === 2;
  const absoluteColumn = mode === 1 || mode === 3;
  const prefix = !sheet ? '' : (/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheet) ? sheet : `'${sheet.replaceAll("'", "''")}'`) + '!';
  if (a1Style) return `${prefix}${absoluteColumn ? '$' : ''}${columnName(column)}${absoluteRow ? '$' : ''}${row}`;
  return `${prefix}R${absoluteRow ? row : `[${row}]`}C${absoluteColumn ? column : `[${column}]`}`;
}

function relativeCoordinate(value: string, current: number): number {
  if (!value) return current;
  return value.startsWith('[') ? current + Number(value.slice(1, -1)) : Number(value);
}

function r1c1Endpoint(value: string, cell: Cell): { type: string; text: string } | undefined {
  const point = /^R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?$/iu.exec(value);
  if (point) {
    const row = relativeCoordinate(point[1] ?? '', cell.row);
    const column = relativeCoordinate(point[2] ?? '', cell.column);
    if (xlsxLookupCoordinate(row, MAX_XLSX_ROW) && xlsxLookupCoordinate(column, MAX_XLSX_COLUMN)) {
      return { type: 'cell', text: formatXlsxCellReference({ row, column }) };
    }
    return;
  }
  const axis = /^([RC])(\[-?\d+\]|\d+)?$/iu.exec(value);
  if (!axis) return;
  if (!axis[1]) return;
  const rows = axis[1].toUpperCase() === 'R';
  const coordinate = relativeCoordinate(axis[2] ?? '', rows ? cell.row : cell.column);
  if (!xlsxLookupCoordinate(coordinate, rows ? MAX_XLSX_ROW : MAX_XLSX_COLUMN)) return;
  return { type: axis[1].toUpperCase(), text: rows ? String(coordinate) : columnName(coordinate) };
}

/** Converts a local or sheet-qualified R1C1 cell, range, column or row to A1. */
export function xlsxR1C1ToA1(source: string, cell: Cell): string | undefined {
  const sheetEnd = source.lastIndexOf('!') + 1;
  const [start, end, extra] = source.slice(sheetEnd).split(':');
  if (!start || extra !== undefined) return;
  const first = r1c1Endpoint(start, cell);
  if (!first) return;
  const last = end === undefined ? first : r1c1Endpoint(end, cell);
  if (last?.type !== first.type) return;
  const address = end === undefined && first.type === 'cell' ? first.text : `${first.text}:${last.text}`;
  return source.slice(0, sheetEnd) + address;
}

/** The zero subscript selects the whole axis. A one-row source accepts a single column index. */
export function xlsxIndexAxes(height: number, width: number, row: number, column: number | undefined) {
  if (column === undefined && height === 1) [row, column] = [row ? 1 : 0, row];
  column ??= width === 1 ? 1 : 0;
  if (row < 0 || column < 0 || row > height || column > width) return;
  return { top: row ? row - 1 : 0, bottom: row ? row - 1 : height - 1,
    left: column ? column - 1 : 0, right: column ? column - 1 : width - 1 };
}
