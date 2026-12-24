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
import type { OoxmlXmlElement as XmlElement } from '../opc/ooxml/index.js';
import { OOXML_NAMESPACE } from '../opc/ooxml/namespaces.js';
import { parseOoxmlPackageModel, resolveOoxmlOfficeDocumentPart } from '../opc/ooxml/packageModel.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml,
  serializeOoxmlXml, setOoxmlAttribute } from '../opc/ooxml/xmlAst.js';
import { readArchiveText, readOoxmlArchive, writeArchiveText, writeOoxmlArchive } from '../opc/opc/package.js';
import { sheetAddress, sheetColumn, sheetRange } from '../sheet-layout.js';

type ChartNode = { children: readonly { kind: string; name?: { localName: string } }[] };
type Relationship = { id: string; type: string; target: string; targetMode: string; resolvedTarget: string };
export function chartWorkbook(root: ChartNode | undefined, relationships: readonly Relationship[]) {
  const data = root?.children.find(node => node.kind === 'element' && node.name?.localName === 'externalData');
  if (!data) return;
  const id = getOoxmlAttribute(data, OOXML_NAMESPACE.relationshipAttributes, 'id')
    ?? getOoxmlAttribute(data, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
  // An external writer can store a linked spreadsheet as an external oleObject on chartSpace.
  // Keep that reference read-only. An embedded OLE binary is not an XLSX.
  const relationship = relationships.find(relation => relation.id === id && (relation.type.endsWith('/package') ||
    (relation.targetMode === 'External' && relation.type.endsWith('/oleObject'))));
  if (!relationship) return { kind: 'missing' as const, relationshipId: id };
  if (relationship.targetMode === 'External') return { kind: 'external' as const, relationshipId: id, target: relationship.target };
  return { kind: 'embedded' as const, relationshipId: id, partPath: relationship.resolvedTarget };
}

type CellChange = { sheet: string; cell: string; value: string | number; insert?: true; clear?: true };
export type ChartWorkbookCellValues = Readonly<Record<string, CellChange['value']>>;
function readChartWorkbook(bytes: Uint8Array, embedded = false) {
  // A nested archive is expanded in addition to its parent. Keep the chart
  // cache viewable when the editable worksheet exceeds this memory budget.
  const entries = readOoxmlArchive(bytes, embedded ? {
    maxCompressedBytes: 32 * 1024 * 1024, maxPartUncompressedBytes: 32 * 1024 * 1024,
    maxTotalUncompressedBytes: 64 * 1024 * 1024,
  } : {});
  const model = parseOoxmlPackageModel(entries);
  const workbookPart = resolveOoxmlOfficeDocumentPart(entries, {
    label: 'XLSX',
    relationshipTypes: [OOXML_NAMESPACE.relationshipAttributes + '/officeDocument', OOXML_NAMESPACE.strictRelationshipAttributes + '/officeDocument'],
    contentTypes: ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'],
  }, model);
  const workbook = parseOoxmlXml(readArchiveText(entries, workbookPart), workbookPart);
  const root = workbook.children.find(node => node.kind === 'element');
  const namespace = root?.name.namespaceUri;
  if (!root || namespace !== OOXML_NAMESPACE.spreadsheetml && namespace !== OOXML_NAMESPACE.strictSpreadsheetml) {
    throw new Error('Invalid embedded workbook namespace');
  }
  const relations: readonly Relationship[] = model.relationshipSets.find(({ sourcePart }: { sourcePart: string }) => sourcePart === workbookPart)?.relationships ?? [];
  const sheetList = firstOoxmlElement(root, namespace, 'sheets');
  if (!sheetList) throw new Error('Missing embedded workbook sheets');
  const sheets = childOoxmlElements(sheetList, namespace, 'sheet');
  // The model has already inspected every relationship part, including
  // signature targets, with default OPC case and path normalization.
  const signed = model.specialParts.signatures.length > 0;
  return { entries, workbookPart, workbook, root, namespace, relations, sheets, signed };
}

const worksheets = new WeakMap<ChartWorkbook, Map<string, ReturnType<typeof loadWorksheet>>>();
function chartSheet(source: ChartWorkbook, name: string) {
  let sheets = worksheets.get(source);
  if (!sheets) worksheets.set(source, sheets = new Map<string, ReturnType<typeof loadWorksheet>>());
  const key = name.toLowerCase();
  let sheet = sheets.get(key);
  if (!sheet) {
    sheet = loadWorksheet(source, name);
    sheets.set(key, sheet);
  }
  return sheet;
}

function loadWorksheet(source: ChartWorkbook, name: string) {
  const { entries, namespace, sheets, relations } = source;
  const sheet = sheets.find(candidate => getOoxmlAttribute(candidate, undefined, 'name')?.toLowerCase() === name.toLowerCase());
  const id = getOoxmlAttribute(sheet, OOXML_NAMESPACE.relationshipAttributes, 'id')
    ?? getOoxmlAttribute(sheet, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
  const part = relations.find(item => item.id === id && item.type.endsWith('/worksheet') && item.targetMode === 'Internal')?.resolvedTarget;
  if (!part || !entries.has(part)) throw new Error('Cannot find the chart worksheet: ' + name);
  const worksheet = parseOoxmlXml(readArchiveText(entries, part), part);
  const sheetRoot = worksheet.children.find(node => node.kind === 'element');
  if (!sheetRoot) throw new Error('Missing chart worksheet root: ' + name);
  const data = firstOoxmlElement(sheetRoot, namespace, 'sheetData');
  if (!data) throw new Error('Missing chart worksheet data: ' + name);
  const cells = new Map<string, XmlElement>();
  for (const row of childOoxmlElements(data, namespace, 'row')) {
    for (const cell of childOoxmlElements(row, namespace, 'c')) {
      const address = getOoxmlAttribute(cell, undefined, 'r');
      if (!address) throw new Error('Missing chart source cell address');
      cells.set(address, cell);
    }
  }
  return { part, sheetRoot, worksheet, cells };
}

type ChartWorkbook = ReturnType<typeof readChartWorkbook>;

type ChartSourceCell = Readonly<{ value?: string | number }>;
export type ChartSourceSheet = (name: string) =>
  (row: number, column: number, edited?: string | number) => ChartSourceCell | undefined;
type ChartWorkbookSource = Uint8Array | ChartSourceSheet;

function workbookSourceSheet(source: ChartWorkbook, loaded?: ReturnType<typeof chartSheet>): ChartSourceSheet {
  const { namespace, relations, entries } = source;
  const text = (node: XmlElement | undefined) => node?.children.map(item => 'value' in item ? item.value : '').join('') ?? '';
  const richText = (item: XmlElement | undefined) => item ? childOoxmlElements(item, namespace, undefined)
    .map((child: XmlElement) => child.name.localName === 't' ? text(child)
      : child.name.localName === 'r' ? text(firstOoxmlElement(child, namespace, 't')) : '').join('') : '';
  return name => {
    const { cells } = loaded ?? chartSheet(source, name);
    let strings: XmlElement[] | undefined;
    return (row, column, edited) => {
      const cell = cells.get(sheetColumn(column) + row);
      if (!cell) return undefined;
      if (edited !== undefined) return { value: edited };
      const type = getOoxmlAttribute(cell, undefined, 't');
      const value = text(firstOoxmlElement(cell, namespace, 'v'));
      if (type === 'inlineStr') return { value: richText(firstOoxmlElement(cell, namespace, 'is')) };
      if (type === 'str') return { value };
      if (type === 's' && /^\d+$/u.test(value)) {
        const part = relations.find(item => item.targetMode === 'Internal' && item.type.endsWith('/sharedStrings'))?.resolvedTarget;
        if (part && entries.has(part)) {
          if (!strings) {
            const table = parseOoxmlXml(readArchiveText(entries, part), part).children.find(node => node.kind === 'element');
            strings = table ? childOoxmlElements(table, namespace, 'si') : [];
          }
          return { value: richText(strings?.[Number(value)]) };
        }
      }
      if ((!type || type === 'n') && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(value) && Number.isFinite(Number(value))) {
        return { value: Number(value) };
      }
      return {};
    };
  };
}

export type ChartWorkbookAst = Readonly<{
  kind: 'xlsx.chart-source';
  signed: boolean;
  sheets: readonly Readonly<{
    name: string;
    protected: boolean;
    insertableRows?: readonly number[];
    cells: Readonly<Record<string, Readonly<{ value?: number | string; formula: boolean }>>>;
  }>[];
}>;

// A missing point can be filled only in an existing, unambiguous row.
// Never infer insertion locations from the chart cache or extend a table.
function chartRows(root: XmlElement | undefined, namespace: string) {
  if (!root) return;
  const data = firstOoxmlElement(root, namespace, 'sheetData');
  if (!data || firstOoxmlElement(root, namespace, 'mergeCells') || firstOoxmlElement(root, namespace, 'tableParts')) return;
  const rows = new Map<number, XmlElement>();
  let previous = 0;
  for (const row of childOoxmlElements(data, namespace, 'row')) {
    const index = Number(getOoxmlAttribute(row, '', 'r'));
    if (!Number.isSafeInteger(index) || index <= previous) return;
    previous = index;
    let last = 0;
    for (const cell of childOoxmlElements(row, namespace, 'c')) {
      const ref = getOoxmlAttribute(cell, '', 'r');
      const address = ref && sheetAddress(ref);
      if (!address || address.row !== index || address.column <= last || ref !== sheetColumn(address.column) + index) return;
      last = address.column;
    }
    if (last) rows.set(index, row);
  }
  return rows;
}

/** The native worksheet subset needed by an embedded chart. Package bytes,
 * XML, caches and other workbook features stay outside this value tree. */
export function parseChartWorkbookAst(bytes: Uint8Array,
  onFormula?: (sheet:string, cell:string, text:string, kind:string) => void): ChartWorkbookAst {
  const source = readChartWorkbook(bytes, true);
  const { namespace } = source;
  let remaining = 250_000;
  const names = new Set<string>();
  const sheets = source.sheets.map((node: XmlElement) => {
    const name = getOoxmlAttribute(node, undefined, 'name');
    if (!name || names.has(name.toLowerCase())) throw new Error('The embedded chart worksheet name is ambiguous');
    names.add(name.toLowerCase());
    const loaded = chartSheet(source, name);
    remaining -= loaded.cells.size;
    if (remaining < 0) throw new RangeError('The embedded chart worksheet exceeds the editable cell limit');
    const lookup = workbookSourceSheet(source, loaded)(name);
    const guard = firstOoxmlElement(loaded.sheetRoot, namespace, 'sheetProtection');
    const cells: Record<string, Readonly<{ value?: number | string; formula: boolean }>> = {};
    Reflect.setPrototypeOf(cells, null);
    for (const [address, cell] of loaded.cells) {
      const range = sheetRange(address);
      if (!range) continue;
      const { row, column } = range.start;
      const formula = firstOoxmlElement(cell, namespace, 'f');
      if (formula && onFormula) onFormula(name,address,formula.children.map(item => 'value' in item ? item.value : '').join(''),
        getOoxmlAttribute(formula,undefined,'t') ?? 'normal');
      cells[address] = Object.freeze({ ...lookup(row, column), formula: !!formula });
    }
    const rows = chartRows(loaded.sheetRoot, namespace);
    return Object.freeze({ name, protected: ['1', 'true'].includes(getOoxmlAttribute(guard, undefined, 'sheet') ?? ''),
      ...(rows && { insertableRows: Object.freeze([...rows.keys()]) }), cells: Object.freeze(cells) });
  });
  return Object.freeze({ kind: 'xlsx.chart-source', sheets: Object.freeze(sheets),
    signed: source.signed });
}

export function chartWorkbookAstSource(book: ChartWorkbookAst): ChartSourceSheet {
  return name => {
    const sheet = book.sheets.find(item => item.name.toLowerCase() === name.toLowerCase());
    if (!sheet) throw new Error('Cannot find the chart worksheet: ' + name);
    return (row, column, edited) => {
      const cell = sheet.cells[sheetColumn(column) + row];
      return cell && edited !== undefined ? { value: edited } : cell;
    };
  };
}

export function editChartWorkbookAst(book: ChartWorkbookAst, values: ChartWorkbookCellValues,
  numericPoints?: ReadonlyMap<string, string | number>) {
  const pending = new Map<string, CellChange[]>();
  const changes: CellChange[] = [];
  for (const [key, value] of Object.entries(values)) {
    const split = key.lastIndexOf('!');
    const name = key.slice(0, split);
    const cell = key.slice(split + 1);
    const sheet = book.sheets.find(item => item.name.toLowerCase() === name);
    const original = sheet?.cells[cell];
    const previous = numericPoints?.get(key);
    if (previous !== undefined && previous !== (original?.value ?? ''))
      throw new Error('The chart cache no longer matches the source cell: ' + cell);
    if (original && original.value === value) continue;
    if (book.signed) throw new Error('The chart workbook is digitally signed');
    if (sheet?.protected) throw new Error('The chart worksheet is protected: ' + name);
    const insert = !original && previous === '' && Number.isFinite(value);
    const clear = Number.isFinite(previous) && value === '';
    if (!sheet || original?.formula || (!original && !(insert && sheet.insertableRows?.includes(sheetAddress(cell)?.row ?? 0))))
      throw new Error('The chart source is not a writable data cell: ' + cell);
    const change: CellChange = Object.freeze({ sheet: sheet.name, cell, value,
      ...(insert && { insert: true as const }), ...(clear && { clear: true as const }) });
    changes.push(change);
    let batch = pending.get(name);
    if (!batch) pending.set(name, batch = []);
    batch.push(change);
  }
  if (!changes.length) return { ast: book, changes };
  const sheets = book.sheets.map(sheet => {
    const updated = pending.get(sheet.name.toLowerCase());
    if (!updated) return sheet;
    const cells = { ...sheet.cells };
    Reflect.setPrototypeOf(cells, null);
    for (const { cell, value, clear } of updated) cells[cell] = Object.freeze({ formula: false, ...(!clear && { value }) });
    return Object.freeze({ ...sheet, cells: Object.freeze(cells) });
  });
  return { ast: Object.freeze({ ...book, sheets: Object.freeze(sheets) }), changes: Object.freeze(changes) };
}

function readChartSourceName(sheet: ChartSourceSheet, formula: string, pending: ChartWorkbookCellValues): string {
  const range = sheetRange(formula);
  if (!range?.sheet || range.start.column !== range.end.column || range.start.row !== range.end.row) {
    throw new Error('The chart series name requires a single local cell');
  }
  const { row, column } = range.start;
  const address = sheetColumn(column) + row;
  const value = sheet(range.sheet)(row, column, pending[range.sheet.toLowerCase() + '!' + address])?.value;
  if (typeof value !== 'string' || !value.trim() || value.length > 512) {
    throw new Error('The chart series requires a saved text name at ' + address);
  }
  return value;
}

export function readChartWorkbookSeries(source: ChartWorkbookSource, nameFormula: string, valueFormula: string, expected: number,
  pending: ChartWorkbookCellValues = {}) {
  const sheet = typeof source === 'function' ? source : workbookSourceSheet(readChartWorkbook(source));
  return { name: readChartSourceName(sheet, nameFormula, pending), values: readChartSourceValues(sheet, valueFormula, expected, pending) };
}

export function readChartWorkbookValues(source: ChartWorkbookSource, formula: string, expected: number, pending: ChartWorkbookCellValues = {}): number[] {
  const sheet = typeof source === 'function' ? source : workbookSourceSheet(readChartWorkbook(source));
  return readChartSourceValues(sheet, formula, expected, pending);
}

function readChartSourceValues(sheet: ChartSourceSheet, formula: string, expected: number, pending: ChartWorkbookCellValues): number[] {
  const range = sheetRange(formula);
  if (!range?.sheet) throw new Error('The chart workbook source must be a local cell range');
  const sheetName = range.sheet.toLowerCase();
  const rows = range.end.row - range.start.row;
  const cols = range.end.column - range.start.column;
  if (!Number.isSafeInteger(expected) || expected < 1 || rows + cols + 1 !== expected || rows > 0 && cols > 0) {
    throw new Error('The chart source values must match the existing category count in one row or column');
  }
  const getCell = sheet(range.sheet);
  return Array.from({ length: expected }, (_, offset) => {
    const column = range.start.column + (cols ? offset : 0);
    const row = range.start.row + (rows ? offset : 0);
    const address = sheetColumn(column) + row;
    const value = getCell(row, column, pending[sheetName + '!' + address])?.value;
    if (typeof value !== 'number' || !Number.isFinite(value)) {
      throw new Error('The chart source requires a saved numeric value at ' + address);
    }
    return value;
  });
}

// Standalone callers still compile immediately. A parent document can validate
// and retain the typed cell changes until its own explicit save.
export function inspectChartWorkbook(bytes: Uint8Array) {
  const source = readChartWorkbook(bytes);
  return { sheet: workbookSourceSheet(source),
    validate: (changes: readonly CellChange[]) => applyChartCells(source, changes, true) };
}

export function writeChartWorkbook(bytes: Uint8Array, changes: readonly CellChange[], options: { simpleText?: boolean; appendRows?: boolean; hostFormat?: 'pptx' } = {}): Uint8Array {
  const source = readChartWorkbook(bytes);
  applyChartCells(source, changes, false, options);
  return writeOoxmlArchive(source.entries);
}

function applyChartCells(source: ChartWorkbook, changes: readonly CellChange[], validateOnly: boolean, options: { simpleText?: boolean; appendRows?: boolean; hostFormat?: 'pptx' } = {}) {
  const { entries, workbookPart, workbook, root, namespace } = source;
  if (source.signed) throw new Error('The chart workbook is digitally signed');
  const bySheet = Map.groupBy(changes, item => item.sheet.toLowerCase());
  for (const [name, updates] of bySheet) {
    const { part, sheetRoot, worksheet, cells } = chartSheet(source, name);
    const protection = firstOoxmlElement(sheetRoot, namespace, 'sheetProtection');
    if (['1', 'true'].includes(getOoxmlAttribute(protection, undefined, 'sheet') ?? '')) throw new Error('The chart worksheet is protected: ' + name);
    if (options.appendRows) {
      const data = firstOoxmlElement(sheetRoot,namespace,'sheetData');
      if (!data || ['mergeCells','tableParts'].some(key=>firstOoxmlElement(sheetRoot,namespace,key))) {
        throw new Error('Cannot append chart rows to a structured or merged worksheet');
      }
      const rowNodes = childOoxmlElements(data,namespace,'row');
      let last = 0;
      for(const row of rowNodes) {
        const number = Number(getOoxmlAttribute(row,undefined,'r'));
        if (!Number.isSafeInteger(number) || number<=last) throw new Error('Ambiguous chart worksheet row order');
        last = number;
      }
      const byRow = new Map<number,{cell:string;column:number}[]>();
      for (const {cell} of updates) {
        const address = sheetRange(cell)?.start;
        if (!address || cells.has(cell) || address.row<=last) throw new Error('The chart row is not empty');
        const list = byRow.get(address.row) ?? [];
        list.push({cell,column:address.column});
        byRow.set(address.row,list);
      }
      const tag = (name:string)=>ooxmlName(data.name.prefix,name,namespace);
      for (const [index,list] of [...byRow].sort(([a],[b])=>a-b)) {
        if(index!==last+1) throw new Error('The chart row is not adjacent to its source');
        const row = ooxmlElement(tag('row'), [{name:ooxmlName('','r',''),value:String(index)}]);
        for(const {cell,column} of list.sort((a,b)=>a.column-b.column)) {
          if (sheetColumn(column)+index!==cell || cells.has(cell)) throw new Error('Invalid appended chart cell');
          const node = {...ooxmlElement(tag('c')),attributes:[{name:ooxmlName('','r',''),value:cell}]};
          cells.set(cell,node);
          row.children.push(node);
        }
        data.children.push(row);
        last = index;
      }
    }
    const filling = updates.some(item => item.insert);
    if (options.appendRows || filling) {
      const dimension = firstOoxmlElement(sheetRoot,namespace,'dimension');
      if (dimension) {
        const old = sheetRange(getOoxmlAttribute(dimension,undefined,'ref') ?? '');
        if (!old || old.sheet) throw new Error('Invalid chart worksheet dimension');
        let lo = old.start.column, hi = old.end.column, top = old.start.row, bottom = old.end.row;
        for (const {cell} of updates) {
          const address = sheetAddress(cell);
          if (!address) throw new Error('Invalid worksheet cell address');
          lo = Math.min(lo,address.column);
          hi = Math.max(hi,address.column);
          top = Math.min(top,address.row);
          bottom = Math.max(bottom,address.row);
        }
        setOoxmlAttribute(dimension,ooxmlName('','ref',''),sheetColumn(lo)+top+':'+sheetColumn(hi)+bottom);
      }
    }
    if (filling) {
      const rows = options.hostFormat === 'pptx' && chartRows(sheetRoot, namespace);
      for (const {cell, insert, value} of updates) {
        if (!insert) continue;
        const address = sheetAddress(cell);
        const row = address && rows && rows.get(address.row);
        if (!row || !address || cells.has(cell) || !Number.isFinite(value) || cell !== sheetColumn(address.column) + address.row)
          throw new Error('The chart source has no writable gap at ' + cell);
        const node = ooxmlElement(ooxmlName(row.name.prefix, 'c', namespace));
        setOoxmlAttribute(node, ooxmlName('', 'r', ''), cell);
        const pos = row.children.findIndex(item => item.kind === 'element' && item.name && item.name.namespaceUri === namespace &&
          (item.name.localName === 'extLst' || item.name.localName === 'c' &&
            (sheetAddress(getOoxmlAttribute(item, '', 'r') ?? '')?.column ?? 0) > address.column));
        row.children.splice(pos < 0 ? row.children.length : pos, 0, node);
        const spans = getOoxmlAttribute(row, '', 'spans');
        if (spans && !spans.split(/\s+/u).some((span: string) => {
          const [lo, hi] = span.split(':').map(Number);
          return lo !== undefined && hi !== undefined && lo <= address.column && hi >= address.column;
        })) setOoxmlAttribute(row, ooxmlName('', 'spans', ''), undefined);
        cells.set(cell, node);
      }
    }
    for (const change of updates) {
      const cell = cells.get(change.cell);
      if (!cell || firstOoxmlElement(cell, namespace, 'f')) throw new Error('The chart source is not a writable data cell: ' + change.cell);
      if (validateOnly) continue;
      if (change.clear && (options.hostFormat !== 'pptx' || change.value !== '')) throw new Error('Invalid chart point clear');
      cell.children = cell.children.filter(node => node.kind !== 'element' || !node.name || node.name.namespaceUri !== namespace ||
        !['v', 'is'].includes(node.name.localName));
      if (change.clear) {
        setOoxmlAttribute(cell, ooxmlName('', 't', ''), undefined);
        continue;
      }
      const tag = (localName: string) => ooxmlName(cell.name.prefix, localName, namespace);
      const value = { kind: 'text' as const, value: String(change.value) };
      const isText = typeof change.value === 'string';
      setOoxmlAttribute(cell, ooxmlName('', 't', ''), isText ? 'inlineStr' : 'n');
      const replacement = { ...ooxmlElement(tag(isText ? 'is' : 'v')), children: isText ? [{
        ...ooxmlElement(tag('t')), children: [value], attributes: options.simpleText ? [] : [{ name: ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), value: 'preserve' }],
      }] : [value] };
      cell.children.unshift(replacement);
    }
    if (!validateOnly) writeArchiveText(entries, part, serializeOoxmlXml(worksheet));
  }
  const calculation = firstOoxmlElement(root, namespace, 'calcPr');
  if (calculation && !validateOnly) {
    setOoxmlAttribute(calculation, ooxmlName('', 'fullCalcOnLoad', ''), '1');
    writeArchiveText(entries, workbookPart, serializeOoxmlXml(workbook));
  }
}
