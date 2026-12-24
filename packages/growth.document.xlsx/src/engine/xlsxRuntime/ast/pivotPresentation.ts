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
import { sheetRange } from '@mokrew/document/sheet-layout';
import type { Pivot, XlsxPivotMetadata } from './pivotMetadataView.js';
import { canEditPivotGroup,pivotGroupCache } from '../spreadsheet/pivotGroupEditor.js';

type Group = { row: number; column: number; collapsed: boolean };
type Total = { start: number; end: number; index: number; kind: 'grand' | 'subtotal' };
type Toggle = {row:number;column:number;pivotId:string;rowIndex:number};
const valueTypes = new Set(['default', 'sum', 'countA', 'avg', 'max', 'min', 'product', 'count', 'stdDev', 'stdDevP', 'var', 'varP']);

function readAxis(table: Pivot, orientation: 'row' | 'column', region: NonNullable<ReturnType<typeof sheetRange>>,
  groups: Group[], totals: Total[],toggles:Toggle[],catalog:XlsxPivotMetadata|undefined) {
  const axis = orientation === 'row' ? table.rowAxis : table.columnAxis;
  const location = table.location;
  if (!axis?.items || !location) return;
  const rowAxis = orientation === 'row';
  const start = rowAxis ? region.start.row + (location.firstDataRow ?? 0) : region.start.column + (location.firstDataColumn ?? 0);
  const limit = rowAxis ? region.end.row : region.end.column;
  const others = rowAxis ? [region.start.column, region.end.column] : [region.start.row, region.end.row];
  const slots = axis.fields.flatMap((field, slot) => field !== undefined && field >= 0 ? [{ field, slot }] : []);
  const compact = rowAxis && table.layout?.mode === 'compact';
  const headRows = Math.max(0, (location.firstDataRow ?? 0) - slots.length);
  let previous: number[] = [];
  const shown = new Set<string>();
  for (const [index, entry] of axis.items.entries()) {
    const coordinate = start + index;
    if (coordinate > limit) break;
    if (entry.repeat > previous.length) continue;
    const indexes = [...previous.slice(0, entry.repeat), ...entry.indexes];
    previous = indexes;
    const kind = entry.kind === 'grand' ? 'grand' : valueTypes.has(entry.kind) ? 'subtotal' : undefined;
    if (kind) totals.push({ kind, index: coordinate, start: itemAt(others, 0), end: itemAt(others, 1) });
    if (table.showDrill === false || entry.kind === 'grand' || entry.kind === 'blank') continue;
    for (const [level, { field, slot }] of slots.slice(0, -1).entries()) {
      if (slot < entry.repeat || indexes[slot] === undefined || kind === 'subtotal' && slot > entry.repeat) continue;
      const item = table.fields?.[field]?.items?.[indexes[slot]];
      if (!item || item.hidden) continue;
      const key = indexes.slice(0, slot + 1).join('/');
      if (shown.has(key)) continue;
      shown.add(key);
      const next = axis.items[index + 1];
      const collapsed = item.detailsHidden ?? (entry.kind !== 'data' && !(next && next.kind !== 'grand' && next.repeat > slot));
      const group = rowAxis ? { row: coordinate, column: region.start.column + (compact ? 0 : level), collapsed }
        : { row: region.start.row + headRows + level, column: coordinate, collapsed };
      if (group.row <= region.end.row && group.column <= region.end.column) {
        if(!table.showDrill)continue;
        groups.push(group);
        if (canEditPivotGroup(table,pivotGroupCache(catalog,table),orientation,slot,entry.kind)) {
          toggles.push({row:group.row,column:group.column,pivotId:table.id,rowIndex:index});
        }
      }
    }
  }
}

export function xlsxPivotPresentation(catalog: XlsxPivotMetadata | undefined, sourcePart: string | undefined) {
  if (!sourcePart) return;
  const groups: Group[] = [], rowTotals: Total[] = [], columnTotals: Total[] = [], toggles:Toggle[]=[];
  for (const report of catalog?.pivotTables ?? []) {
    if (report.sourcePart !== sourcePart || !report.location) continue;
    const range = sheetRange(report.location.reference);
    if (!range) continue;
    readAxis(report,'row',range,groups,rowTotals,toggles,catalog);
    readAxis(report,'column',range,groups,columnTotals,toggles,catalog);
  }
  if (groups.length || rowTotals.length || columnTotals.length) return { groups,rowTotals,columnTotals,toggles };
  return undefined;
}
