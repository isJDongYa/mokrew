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
import type { parseXlsxCellRangeReference } from './cellReference.js';
import { xlsxDateTimeToSerial } from './dateSerial.js';

export type PivotValue = string | number | boolean | null;
export type CacheField = { name: string; databaseField?:boolean; formula?:string; sharedItems: readonly unknown[]; sharedItemTypes?: readonly string[];
  group?: { items: readonly unknown[]; itemTypes?: readonly string[] } };
export type TableField = { name?: string; axis?:string; dataField?:boolean; items?: readonly { cacheIndex?: number; kind: string; hidden?: boolean; caption?: string }[] };
export type AxisEntry = { kind: string; dataField?: number; repeat: number; indexes: readonly number[] };
export type Axis = { missingItems?:boolean; fields: readonly (number | undefined)[]; items: readonly AxisEntry[] };
export type Area = { sheetId: string; top: number; left: number; bottom: number; right: number };
export type Table = {
  cacheId: number;
  cachePartPath?: string;
  sourcePart: string;
  layout?:{mode:string};
  rowGrandTotals?:boolean;
  columnGrandTotals?:boolean;
  grandTotalCaption?:string;
  hasFilters?:boolean;
  showHeaders?:boolean;
  refreshDataOnOpen?:boolean;
  location?: { firstHeaderRow?:number; reference: string; firstDataRow: number; firstDataColumn: number; rowPageCount?: number; columnPageCount?: number };
  fields: readonly TableField[];
  dataFields: readonly { name: string; field: number; subtotal?:string; showDataAs?:string }[];
  rowAxis: Axis;
  columnAxis: Axis;
  dataOnRows?: boolean;
  pageFields?: readonly { field?: number; selected?: number; caption?: string }[];
};
export type Sheet = { sheet: { id: string }; model: { partPath: string } };
export type Cache = { cacheId?:number; partPath:string; fields:readonly CacheField[]; invalid?:boolean; refreshOnLoad?:boolean; saveData?:boolean;
  source?:{kind:string;relationshipId?:string}; recordCount?:number; calculatedItems?:readonly unknown[];
  records?:{rows:readonly (readonly unknown[])[]} };
export type Catalog = { pivotTables?: readonly Table[]; pivotCacheDefinitions?: readonly Cache[] };
export type Literal = (sheetId:string,row:number,column:number)=>number|string|undefined;
export type DataSystem = import('./spreadsheetTypes.js').XlsxDateSystem;
export type Criteria = { field: string; value: PivotValue };
export type BoundTable = { table: Table & { location: NonNullable<Table['location']> }; sheetId: string;
  range: ReturnType<typeof parseXlsxCellRangeReference> };
export type Coordinate = { position: number; values: Map<number, PivotValue[]>; measure?: number };

export function cacheItem(field: CacheField | undefined, index: number | undefined, dateSystem: DataSystem): PivotValue | undefined {
  if (index === undefined) return undefined;
  const values = field?.group?.items.length ? field.group.items : field?.sharedItems;
  const types = field?.group?.items.length ? field.group.itemTypes : field?.sharedItemTypes;
  const value = values?.[index];
  if (typeof value === 'string' && types?.[index] === 'd') {
    const date = new Date(value.endsWith('Z') || /[+-]\d\d:\d\d$/u.test(value) ? value : value + 'Z');
    if (!Number.isNaN(date.getTime())) return xlsxDateTimeToSerial({
      year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate(),
      hour: date.getUTCHours(), minute: date.getUTCMinutes(), second: date.getUTCSeconds(),
      nanosecond: date.getUTCMilliseconds() * 1_000_000,
    }, dateSystem);
  }
  if (value === null || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value;
  return undefined;
}
