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
import { cacheItem, type PivotValue, type BoundTable, type Cache, type Literal,
  type Coordinate, type DataSystem } from '../spreadsheet/pivotResultTypes.js';

// A compact report can lose rowItems on a round trip. Recover only coordinates
// proven by the local cache AND the literal sheet, never by the formula cache.
type CompactNode = { children: Map<string, CompactNode>; sum: number; shown: boolean };
function compactNode(): CompactNode {
  return { children: new Map<string, CompactNode>(), sum: 0, shown: false };
}

function compactMembers(bound: BoundTable, cache: Cache, read: Literal, records: readonly (readonly unknown[])[],
  measure: number): Coordinate[] | undefined {
  const { table, range: { start, end }, sheetId } = bound;
  const fields: number[] = [];
  for (const index of table.rowAxis.fields) {
    if (index === undefined) return;
    const source = itemAt(cache.fields, index);
    const field = itemAt(table.fields, index);
    if (!source.databaseField || source.group || source.formula !== undefined || !field.items?.length
      || field.items.some(item => item.caption !== undefined || !['data', 'default'].includes(item.kind))) return;
    fields.push(index);
  }
  const root = compactNode();
  for (const record of records) {
    const value = record[measure];
    if (typeof value !== 'number' || !Number.isFinite(value)) return;
    let node = root;
    for (const index of fields) {
      const label = record[index];
      if (typeof label !== 'string' || !label) return;
      let child = node.children.get(label);
      if (!child) {
        const source = itemAt(cache.fields, index);
        const items = itemAt(table.fields, index).items;
        if (!items || items.filter(item => item.kind === 'data' && item.cacheIndex !== undefined
          && source.sharedItems[item.cacheIndex] === label).length !== 1) return;
        child = compactNode();
        node.children.set(label, child);
      }
      child.sum += value;
      node = child;
    }
  }

  // Consecutive rows must describe a single unambiguous preorder. A collapsed
  // group has no visible children. An expanded group must contain all of them.
  const opened = new Set<CompactNode>([root]);
  const stack = [root], path: string[] = [];
  const result: Coordinate[] = [];
  for (let row = start.row + 1; row < end.row; row++) {
    const label = read(sheetId, row, start.column);
    const amount = read(sheetId, row, end.column);
    if (typeof label !== 'string' || typeof amount !== 'number') return;
    let depth = -1;
    for (const [i, parent] of stack.entries()) {
      const candidate = parent.children.get(label);
      if (!candidate || candidate.shown || candidate.sum !== amount) continue;
      if (depth !== -1) return;
      depth = i;
    }
    if (depth === -1) return;
    const parent = itemAt(stack, depth), child = parent.children.get(label);
    if (!child) return;
    opened.add(parent);
    child.shown = true;
    stack.length = depth + 1;
    stack.push(child);
    path.length = depth;
    path.push(label);
    result.push({ position: row - start.row - 1,
      values: new Map(path.map((value, i) => [itemAt(fields, i), [value]])) });
  }
  for (const parent of opened) for (const child of parent.children.values()) if (!child.shown) return;
  return result;
}

export function verifiedCompactRows(bound: BoundTable, cache: Cache, read: Literal, dateSystem: DataSystem): Coordinate[] | undefined {
  const {table,range,sheetId}=bound;
  const {location,rowAxis,columnAxis}=table;
  if(!rowAxis.missingItems||rowAxis.items.length||!rowAxis.fields.length||table.layout?.mode!=='compact'
    ||!table.rowGrandTotals||!table.columnGrandTotals||!table.showHeaders||table.dataOnRows||table.hasFilters
    ||table.refreshDataOnOpen||table.dataFields.length!==1)return;
  if(!table.cachePartPath||cache.source?.kind!=='worksheet'||cache.source.relationshipId!==undefined
    ||cache.invalid||cache.refreshOnLoad||cache.calculatedItems?.length)return;
  const measure=itemAt(table.dataFields, 0);
  if(!measure.name||measure.subtotal!=='sum'||measure.showDataAs!=='normal'||!table.fields[measure.field]?.dataField
    ||!cache.fields[measure.field]?.databaseField||cache.fields[measure.field]?.formula!==undefined)return;
  if(new Set(rowAxis.fields).size!==rowAxis.fields.length||rowAxis.fields.some(index=>
    index===undefined||index<0||!cache.fields[index]||table.fields[index]?.axis!=='axisRow'
    ||table.fields[index]?.items?.some(item=>item.hidden)))return;
  const column=columnAxis.items[0];
  if(columnAxis.fields.length||columnAxis.items.length!==1||column?.kind!=='data'||column.repeat
    ||(column.dataField??0)!==0||column.indexes.some(index=>index!==0))return;
  const {start,end}=range;
  if(location.firstHeaderRow!==0||location.firstDataRow!==1||location.firstDataColumn!==1
    ||start.column+1!==end.column||end.row<start.row+2)return;
  const caption=table.grandTotalCaption??'Grand Total';
  if(!caption||read(sheetId,start.row,end.column)!==measure.name||read(sheetId,end.row,start.column)!==caption)return;
  const total=read(sheetId,end.row,end.column);
  let rows=cache.records?.rows;
  if(typeof total!=='number'||!Number.isFinite(total)||!rows?.length||rows.length!==cache.recordCount)return;
  if(table.pageFields?.length){
    const page = itemAt(table.pageFields, 0);
    const index = page.field;
    if (table.pageFields.length !== 1 || index === undefined || page.selected === undefined
      || location.rowPageCount !== 1 || location.columnPageCount !== 1 || start.row < 3) return;
    const field = table.fields[index], source = cache.fields[index];
    const item = field?.items?.[page.selected];
    if (field?.axis !== 'axisPage' || !source?.databaseField || source.group || source.formula !== undefined
      || item?.kind !== 'data' || item.hidden || item.caption !== undefined || item.cacheIndex !== page.selected
      || field.items?.some(other => other !== item && other.kind === 'data' && !other.hidden)) return;
    const selected = cacheItem(source, item.cacheIndex, dateSystem);
    if (typeof selected !== 'string' || !selected || read(sheetId, start.row - 2, start.column) !== (field.name ?? source.name)
      || read(sheetId, start.row - 2, end.column) !== selected) return;
    rows = rows.filter(row => row[index] === selected);
    if (!rows.length) return;
  }
  let sum=0;
  for(const row of rows){
    const value=row[measure.field];
    if(typeof value!=='number'||!Number.isFinite(value))return;
    sum+=value;
  }
  if(sum!==total)return;
  const grand = {position:end.row-start.row-1, values:new Map<number, PivotValue[]>()};
  const members = compactMembers(bound, cache, read, rows, measure.field);
  return members ? [...members, grand] : table.pageFields?.length ? undefined : [grand];
}
