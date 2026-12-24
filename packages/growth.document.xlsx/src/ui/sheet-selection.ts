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
import type { sheetRange } from '@mokrew/document/sheet-layout';

type Range = NonNullable<ReturnType<typeof sheetRange>>;
type Address = Range['start'];

export const selectionBox = (anchor: Address, focus: Address): Range => ({
  sheet: undefined,
  start: { row: Math.min(anchor.row,focus.row), column: Math.min(anchor.column,focus.column) },
  end: { row: Math.max(anchor.row,focus.row), column: Math.max(anchor.column,focus.column) },
});

export const selectionContains = ({ start, end }: Range, row: number, column: number): boolean =>
  row >= start.row && row <= end.row && column >= start.column && column <= end.column;

export function subtractSheetSelection(source: Range, removed: Range): Range[] {
  const top = Math.max(source.start.row,removed.start.row), bottom = Math.min(source.end.row,removed.end.row);
  const left = Math.max(source.start.column,removed.start.column), right = Math.min(source.end.column,removed.end.column);
  if (top > bottom || left > right) return [source];
  const box = (r1: number,c1: number,r2: number,c2: number): Range => ({sheet:undefined,start:{row:r1,column:c1},end:{row:r2,column:c2}});
  const {start,end} = source;
  const result: Range[] = [];
  if (start.row < top) result.push(box(start.row,start.column,top-1,end.column));
  if (bottom < end.row) result.push(box(bottom+1,start.column,end.row,end.column));
  if (start.column < left) result.push(box(top,start.column,bottom,left-1));
  if (right < end.column) result.push(box(top,right+1,bottom,end.column));
  return result;
}

export function combineSheetSelections(ranges: readonly Range[]): Range[] {
  const regions: Range[] = [];
  for (const range of ranges) {
    const parts = regions.reduce((uncovered, existing) => uncovered.flatMap(part => subtractSheetSelection(part,existing)), [range]);
    for (let part of parts) {
      for (let index = 0; index < regions.length;) {
        const prior = itemAt(regions, index);
        const across = prior.start.row === part.start.row && prior.end.row === part.end.row
          && (prior.end.column + 1 === part.start.column || part.end.column + 1 === prior.start.column);
        const down = prior.start.column === part.start.column && prior.end.column === part.end.column
          && (prior.end.row + 1 === part.start.row || part.end.row + 1 === prior.start.row);
        if (!across && !down) { index++; continue }
        part = {
          sheet: undefined,
          start: { row:Math.min(part.start.row,prior.start.row), column:Math.min(part.start.column,prior.start.column) },
          end: { row:Math.max(part.end.row,prior.end.row), column:Math.max(part.end.column,prior.end.column) },
        };
        regions.splice(index,1);
        index = 0;
      }
      regions.push(part);
    }
  }
  return regions;
}
