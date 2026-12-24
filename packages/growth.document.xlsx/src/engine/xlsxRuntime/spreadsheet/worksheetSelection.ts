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
import { formatXlsxCellReference, parseXlsxCellRangeReference, parseXlsxCellReference } from './cellReference.js';

type Selection = {
  pane?: string;
  activeCell?: string;
  activeCellId?: number;
  ranges?: readonly string[];
};

// External writes mixed absolute A1 references for a whole-row or whole-column
// selection. Only view positions are coordinates independent of copy semantics.
export function viewCell(value: string): string {
  const match = typeof value === 'string' && /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]*)$/u.exec(value.trim());
  if (!match) throw new TypeError(`Invalid XLSX view cell reference: ${value}`);
  return formatXlsxCellReference(parseXlsxCellReference(itemAt(match,1) + itemAt(match,2)));
}

export function viewRange(value: string) {
  if (typeof value !== 'string') throw new TypeError('Invalid XLSX selection range');
  return parseXlsxCellRangeReference(value.split(':').map(viewCell).join(':'));
}

export function worksheetSelection(selection: Selection, reading = false) {
  if (!selection || typeof selection !== 'object' || isList(selection))
    throw new TypeError('XLSX selection must be an object');
  const {pane = 'topLeft', activeCellId: index = 0, ranges = ['A1']} = selection;
  if (pane!=='topLeft' && pane!=='topRight' && pane!=='bottomLeft' && pane!=='bottomRight')
    throw new TypeError(`XLSX selection pane is invalid: ${pane}`);
  if (!isList(ranges) || !ranges.length) throw new TypeError('XLSX selection ranges must not be empty');
  if (!Number.isSafeInteger(index) || index < 0 || index > 0xFFFFFFFF)
    throw new TypeError('Invalid XLSX selection activeCellId');
  const areas = ranges.map(viewRange);
  const activeCell = selection.activeCell === undefined ? areas[index]?.startCell : viewCell(selection.activeCell);
  if (!activeCell) throw new TypeError('XLSX selection activeCellId exceeds ranges count');
  const point = parseXlsxCellReference(activeCell);
  const contains = (area: ReturnType<typeof viewRange>) =>
    point.row >= area.start.row && point.row <= area.end.row &&
    point.column >= area.start.column && point.column <= area.end.column;
  // ECMA-376-1 §18.3.1.78 permits recovery from an invalid index using
  // activeCell. New commands must not publish an explicitly conflicting pair.
  const activeCellId = areas[index] && contains(areas[index]) ? index : areas.findIndex(contains);
  if (activeCellId < 0 || !reading && selection.activeCellId !== undefined && index !== activeCellId)
    throw new TypeError('XLSX selection activeCell is outside the indexed range');
  return Object.freeze({pane,activeCell,activeCellId,ranges:Object.freeze(areas.map(area=>area.reference))});
}
