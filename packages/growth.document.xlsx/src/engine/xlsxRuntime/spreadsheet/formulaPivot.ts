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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { parseXlsxCellRangeReference } from './cellReference.js';
import { verifiedCompactRows } from '../compatibility/compactRows.js';
import { cacheItem, type PivotValue, type CacheField, type TableField, type Axis, type Area, type Sheet,
  type Catalog, type Literal, type DataSystem, type Criteria, type BoundTable, type Coordinate } from './pivotResultTypes.js';

function term(value: string): string {
  return value.toLocaleLowerCase('und');
}

function matches(left: PivotValue, right: PivotValue): boolean {
  return typeof left === 'string' && typeof right === 'string' ? term(left) === term(right) : left === right;
}

function findTable(catalog: Catalog, sheets: Iterable<Sheet, void, void>, areas: readonly Area[]): BoundTable | undefined {
  const references = new Map([...sheets].map(sheet => [sheet.model.partPath, sheet.sheet.id]));
  for (const table of (catalog.pivotTables ?? []).slice().reverse()) {
    if (!table.location) continue;
    const sheetId = references.get(table.sourcePart);
    if (!sheetId) continue;
    let range: BoundTable['range'];
    try { range = parseXlsxCellRangeReference(table.location.reference) } catch { continue }
    const overlaps = (area: Area, top: number, left: number, bottom: number, right: number) =>
      area.sheetId === sheetId && area.top <= bottom && area.bottom >= top && area.left <= right && area.right >= left;
    const first = range.start;
    const location = table.location;
    const hasPage = (table.location.rowPageCount ?? 0) > 0 && (table.pageFields?.length ?? 0) > 0;
    const isInside = areas.some(area => overlaps(area, first.row, first.column, range.end.row, range.end.column)
      || hasPage && overlaps(area, Math.max(1, first.row - (location.rowPageCount ?? 0) - 1), first.column,
        first.row - 2, first.column + 2 * (location.columnPageCount ?? 1) - 1));
    if (isInside) return { table: { ...table, location: table.location }, sheetId, range };
  }
  return undefined;
}

function decodeAxis(axis: Axis | undefined, fields: readonly TableField[], cache: readonly CacheField[], dateSystem: DataSystem): Coordinate[] | undefined {
  if (!axis) return;
  const dimensions = axis.fields;
  if (!axis.items.length) return dimensions.length ? undefined : [{ position: 0, values: new Map<number, PivotValue[]>() }];
  const decoded: Coordinate[] = [];
  const measureSlot = dimensions.indexOf(-2);
  let previous: number[] = [];
  for (const [position, item] of axis.items.entries()) {
    if (item.kind === 'blank' || item.repeat > previous.length) continue;
    const indexes = [...previous.slice(0, item.repeat), ...item.indexes];
    previous = indexes;
    const values = new Map<number, PivotValue[]>();
    const limit = item.kind === 'grand' ? 0 : item.kind === 'data' ? indexes.length : Math.max(item.repeat, indexes.length - 1);
    let hidden = false;
    for (let slot = 0; slot < limit; slot++) {
      const field = dimensions[slot];
      if (field === undefined || field < 0) continue;
      const itemIndex = indexes[slot];
      const reportItem = itemIndex === undefined ? undefined : fields[field]?.items?.[itemIndex];
      if (reportItem?.hidden) { hidden = true; break }
      const value = cacheItem(cache[field], reportItem?.cacheIndex ?? itemIndex, dateSystem);
      const variants: PivotValue[] = value === undefined ? [] : [value];
      if (reportItem?.caption !== undefined) variants.push(reportItem.caption);
      if (variants.length) values.set(field, variants);
    }
    if (!hidden) decoded.push({ position, values,
      ...optionalField('measure', dimensions.includes(-2) ? item.dataField ?? indexes[measureSlot] : item.dataField) });
  }
  return decoded;
}
function qualifies(values: Map<number, PivotValue[]>, constraints: Map<number, PivotValue>): boolean {
  return values.size === constraints.size && [...values].every(([field, variants]) => {
    const query = constraints.get(field);
    return query !== undefined && variants.some(value => matches(value, query));
  });
}
// A live report or a cache awaiting refresh can change outside the cell graph.
export function hasLocalPivotSnapshots(catalog: Catalog | undefined): boolean {
  const caches = catalog?.pivotCacheDefinitions;
  const tables = catalog?.pivotTables;
  if (!caches?.length || !tables?.length) return false;
  const local = new Map<number, string>();
  for (const cache of caches) {
    if (cache.cacheId === undefined || cache.source?.kind !== 'worksheet' || cache.source.relationshipId !== undefined ||
        cache.invalid || cache.refreshOnLoad || !cache.saveData || !cache.recordCount ||
        cache.records?.rows.length !== cache.recordCount || local.has(cache.cacheId)) return false;
    local.set(cache.cacheId, cache.partPath);
  }
  return tables.every(table => !table.refreshDataOnOpen && local.has(table.cacheId) &&
    (!table.cachePartPath || table.cachePartPath === local.get(table.cacheId)));
}

export function resolveXlsxPivotResult(catalog: Catalog | undefined, sheets: Iterable<Sheet, void, void>, areas: Area[], dataName: string,
  fieldFilters: Criteria[], dateSystem: DataSystem, readLiteral?:Literal): { sheetId: string; row: number; column: number } | undefined {
  if (!catalog) return;
  const bound = findTable(catalog, sheets, areas);
  if (!bound) return;
  const { table, range, sheetId } = bound;
  const definition = catalog.pivotCacheDefinitions?.find(item => item.cacheId === table.cacheId
    && (!table.cachePartPath || table.cachePartPath === item.partPath));
  if (!definition) return;
  const cache=definition.fields;
  const data = term(dataName);
  let measure = table.dataFields.findIndex(field => term(field.name) === data);
  if (measure < 0) measure = table.dataFields.findIndex(field => term(cache[field.field]?.name ?? '') === data);
  if (measure < 0) return;
  const constraints = new Map<number, PivotValue>();
  for (const { field, value } of fieldFilters) {
    const key = term(field);
    const index = cache.findIndex((item, index) => term(item.name) === key || term(table.fields[index]?.name ?? '') === key);
    if (index < 0 || constraints.has(index)) return;
    const page = table.pageFields?.find(item => item.field === index);
    if (page) {
      const selected = cacheItem(cache[index], page.selected, dateSystem);
      if (selected === undefined || !matches(selected, value)) return;
    } else constraints.set(index, value);
  }
  let rows = decodeAxis(table.rowAxis, table.fields, cache, dateSystem);
  const columns = decodeAxis(table.columnAxis, table.fields, cache, dateSystem);
  if (!rows && columns && readLiteral) rows = verifiedCompactRows(bound, definition, readLiteral, dateSystem);
  if (!rows || !columns) return;
  const fieldOnRows = table.rowAxis.fields.includes(-2) || table.dataOnRows === true;
  const rowFields = new Set(table.rowAxis.fields);
  const colFields = new Set(table.columnAxis.fields);
  const rowTests = new Map<number, PivotValue>();
  const colTests = new Map<number, PivotValue>();
  for (const [field, item] of constraints) {
    if (rowFields.has(field)) rowTests.set(field, item);
    else if (colFields.has(field)) colTests.set(field, item);
    else return;
  }
  const candidates = (items: Coordinate[], filter: Map<number, PivotValue>, checkMeasure: boolean, maxPosition: number) =>
    items.filter(item => item.position <= maxPosition && qualifies(item.values, filter)
      && (!checkMeasure || (item.measure ?? 0) === measure));
  const firstRow = range.start.row + table.location.firstDataRow;
  const firstColumn = range.start.column + table.location.firstDataColumn;
  const eligibleRows = candidates(rows, rowTests, fieldOnRows, range.end.row - firstRow);
  const eligibleColumns = candidates(columns, colTests, !fieldOnRows, range.end.column - firstColumn);
  if (eligibleRows.length !== 1 || eligibleColumns.length !== 1) return;
  return { sheetId, row: firstRow + itemAt(eligibleRows, 0).position, column: firstColumn + itemAt(eligibleColumns, 0).position };
}
