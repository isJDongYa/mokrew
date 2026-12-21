import { parseXlsxCellRangeReference } from './cellReference.js';
import { xlsxDateTimeToSerial } from './dateSerial.js';

type PivotValue = string | number | boolean | null;
type CacheField = { name: string; databaseField?:boolean; formula?:string; sharedItems: unknown[]; sharedItemTypes?: string[];
  group?: { items: unknown[]; itemTypes?: string[] } };
type TableField = { name?: string; axis?:string; dataField?:boolean; items?: { cacheIndex?: number; kind: string; hidden: boolean; caption?: string }[] };
type AxisEntry = { kind: string; dataField?: number; repeat: number; indexes: number[] };
type Axis = { missingItems?:boolean; fields: (number | undefined)[]; items: AxisEntry[] };
type Area = { sheetId: string; top: number; left: number; bottom: number; right: number };
type Table = {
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
  fields: TableField[];
  dataFields: { name: string; field: number; subtotal?:string; showDataAs?:string }[];
  rowAxis: Axis;
  columnAxis: Axis;
  dataOnRows?: boolean;
  pageFields?: { field?: number; selected?: number; caption?: string }[];
};
type Sheet = { sheet: { id: string }; model: { partPath: string } };
type Cache = { cacheId:number; partPath:string; fields:CacheField[]; invalid?:boolean; refreshOnLoad?:boolean; saveData?:boolean;
  source?:{kind:string;relationshipId?:string}; recordCount?:number; calculatedItems?:unknown[];
  records?:{rows:readonly (readonly unknown[])[]} };
type Catalog = { pivotTables?: Table[]; pivotCacheDefinitions?: Cache[] };
type Literal = (sheetId:string,row:number,column:number)=>number|string|undefined;
type DataSystem = '1900' | '1904';
type Criteria = { field: string; value: PivotValue };
type BoundTable = { table: Table & { location: NonNullable<Table['location']> }; sheetId: string;
  range: ReturnType<typeof parseXlsxCellRangeReference> };
type Coordinate = { position: number; values: Map<number, PivotValue[]>; measure?: number };

function term(value: string): string {
  return value.toLocaleLowerCase('und');
}

function cacheItem(field: CacheField | undefined, index: number | undefined, dateSystem: DataSystem): PivotValue | undefined {
  if (index === undefined) return undefined;
  const values = field?.group?.items.length ? field.group.items : field?.sharedItems;
  const types = field?.group?.items.length ? field.group.itemTypes : field?.sharedItemTypes;
  const value = values?.[index];
  if (typeof value === 'string' && types?.[index] === 'd') {
    const date = new Date(value.endsWith('Z') || /[+-]\d\d:\d\d$/u.test(value) ? value : value + 'Z');
    if (!Number.isNaN(date.getTime())) return xlsxDateTimeToSerial(date, dateSystem);
  }
  if (value === null || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') return value;
}
function matches(left: PivotValue, right: PivotValue): boolean {
  return typeof left === 'string' && typeof right === 'string' ? term(left) === term(right) : left === right;
}

function findTable(catalog: Catalog, sheets: Iterable<Sheet>, areas: readonly Area[]): BoundTable | undefined {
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
    const hasPage = (table.location.rowPageCount ?? 0) > 0 && (table.pageFields?.length ?? 0) > 0;
    const isInside = areas.some(area => overlaps(area, first.row, first.column, range.end.row, range.end.column)
      || hasPage && overlaps(area, Math.max(1, first.row - (table.location!.rowPageCount ?? 0) - 1), first.column,
        first.row - 2, first.column + 2 * (table.location!.columnPageCount ?? 1) - 1));
    if (isInside) return { table: { ...table, location: table.location }, sheetId, range };
  }
}

function decodeAxis(axis: Axis | undefined, fields: TableField[], cache: CacheField[], dateSystem: DataSystem): Coordinate[] | undefined {
  if (!axis) return;
  const dimensions = axis.fields;
  if (!axis.items.length) return dimensions.length ? undefined : [{ position: 0, values: new Map() }];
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
      measure: dimensions.includes(-2) ? item.dataField ?? indexes[measureSlot] : item.dataField });
  }
  return decoded;
}
function qualifies(values: Map<number, PivotValue[]>, constraints: Map<number, PivotValue>): boolean {
  return values.size === constraints.size && [...values].every(([field, variants]) => {
    const query = constraints.get(field);
    return query !== undefined && variants.some(value => matches(value, query));
  });
}
// A compact report can lose rowItems on a round trip. Recover only coordinates
// proven by the local cache AND the literal sheet, never by the formula cache.
type CompactNode = { children: Map<string, CompactNode>; sum: number; shown: boolean };
function compactNode(): CompactNode {
  return { children: new Map(), sum: 0, shown: false };
}

function compactMembers(bound: BoundTable, cache: Cache, read: Literal, records: readonly (readonly unknown[])[],
  measure: number): Coordinate[] | undefined {
  const { table, range: { start, end }, sheetId } = bound;
  const fields: number[] = [];
  for (const index of table.rowAxis.fields) {
    if (index === undefined) return;
    const source = cache.fields[index]!;
    const field = table.fields[index]!;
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
        const source = cache.fields[index]!;
        const items = table.fields[index]!.items!;
        if (items.filter(item => item.kind === 'data' && item.cacheIndex !== undefined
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
    const parent = stack[depth]!, child = parent.children.get(label)!;
    opened.add(parent);
    child.shown = true;
    stack.length = depth + 1;
    stack.push(child);
    path.length = depth;
    path.push(label);
    result.push({ position: row - start.row - 1,
      values: new Map(path.map((value, i) => [fields[i]!, [value]])) });
  }
  for (const parent of opened) for (const child of parent.children.values()) if (!child.shown) return;
  return result;
}

function verifiedCompactRows(bound: BoundTable, cache: Cache, read: Literal, dateSystem: DataSystem): Coordinate[] | undefined {
  const {table,range,sheetId}=bound;
  const {location,rowAxis,columnAxis}=table;
  if(!rowAxis.missingItems||rowAxis.items.length||!rowAxis.fields.length||table.layout?.mode!=='compact'
    ||!table.rowGrandTotals||!table.columnGrandTotals||!table.showHeaders||table.dataOnRows||table.hasFilters
    ||table.refreshDataOnOpen||table.dataFields.length!==1)return;
  if(!table.cachePartPath||cache.source?.kind!=='worksheet'||cache.source.relationshipId!==undefined
    ||cache.invalid||cache.refreshOnLoad||cache.calculatedItems?.length)return;
  const measure=table.dataFields[0]!;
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
    const page = table.pageFields[0]!;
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

// A live report or a cache awaiting refresh can change outside the cell graph.
export function hasLocalPivotSnapshots(catalog: Catalog | undefined): boolean {
  const caches = catalog?.pivotCacheDefinitions;
  const tables = catalog?.pivotTables;
  if (!caches?.length || !tables?.length) return false;
  const local = new Map<number, string>();
  for (const cache of caches) {
    if (cache.source?.kind !== 'worksheet' || cache.source.relationshipId !== undefined ||
        cache.invalid || cache.refreshOnLoad || !cache.saveData || !cache.recordCount ||
        cache.records?.rows.length !== cache.recordCount || local.has(cache.cacheId)) return false;
    local.set(cache.cacheId, cache.partPath);
  }
  return tables.every(table => !table.refreshDataOnOpen && local.has(table.cacheId) &&
    (!table.cachePartPath || table.cachePartPath === local.get(table.cacheId)));
}

export function resolveXlsxPivotResult(catalog: Catalog | undefined, sheets: Iterable<Sheet>, areas: Area[], dataName: string,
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
  return { sheetId, row: firstRow + eligibleRows[0]!.position, column: firstColumn + eligibleColumns[0]!.position };
}
