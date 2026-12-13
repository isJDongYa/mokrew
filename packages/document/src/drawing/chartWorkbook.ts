import { OOXML_NAMESPACE } from '../opc/ooxml/namespaces.js';
import { parseOoxmlPackageModel, resolveOoxmlOfficeDocumentPart } from '../opc/ooxml/packageModel.js';
import { childOoxmlElements, firstOoxmlElement, getOoxmlAttribute, ooxmlElement, ooxmlName, parseOoxmlXml,
  serializeOoxmlXml, setOoxmlAttribute } from '../opc/ooxml/xmlAst.js';
import { readArchiveText, readOoxmlArchive, writeArchiveText, writeOoxmlArchive } from '../opc/opc/package.js';
import { sheetColumn, sheetRange } from '../sheet-layout.js';

type ChartNode = { children: readonly { kind: string; name?: { localName: string } }[] };
type Relationship = { id: string; type: string; target: string; targetMode: string; resolvedTarget: string };
type XmlElement = { kind: string; name: ReturnType<typeof ooxmlName>; children: XmlChild[] };
type XmlChild = { kind: string; name?: XmlElement['name']; value?: string };
export function chartWorkbook(root: ChartNode | undefined, relationships: readonly Relationship[]) {
  const data = root?.children.find(node => node.kind === 'element' && node.name?.localName === 'externalData');
  if (!data) return;
  const id = getOoxmlAttribute(data, OOXML_NAMESPACE.relationshipAttributes, 'id')
    ?? getOoxmlAttribute(data, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
  const relationship = relationships.find(relation => relation.id === id && relation.type.endsWith('/package'));
  if (!relationship) return { kind: 'missing' as const, relationshipId: id };
  if (relationship.targetMode === 'External') return { kind: 'external' as const, relationshipId: id, target: relationship.target };
  return { kind: 'embedded' as const, relationshipId: id, partPath: relationship.resolvedTarget };
}

type CellChange = { sheet: string; cell: string; value: string | number };
export type ChartWorkbookCellValues = Readonly<Record<string, CellChange['value']>>;
function readChartWorkbook(bytes: Uint8Array) {
  const entries = readOoxmlArchive(bytes);
  const model = parseOoxmlPackageModel(entries);
  const workbookPart = resolveOoxmlOfficeDocumentPart(entries, {
    label: 'XLSX',
    relationshipTypes: [OOXML_NAMESPACE.relationshipAttributes + '/officeDocument', OOXML_NAMESPACE.strictRelationshipAttributes + '/officeDocument'],
    contentTypes: ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'],
  }, model);
  const workbook = parseOoxmlXml(readArchiveText(entries, workbookPart), workbookPart);
  const root = (workbook.children as readonly XmlElement[]).find(node => node.kind === 'element');
  const namespace = root?.name.namespaceUri;
  if (namespace !== OOXML_NAMESPACE.spreadsheetml && namespace !== OOXML_NAMESPACE.strictSpreadsheetml) {
    throw new Error('Invalid embedded workbook namespace');
  }
  const relations: readonly Relationship[] = model.relationshipSets.find(({ sourcePart }: { sourcePart: string }) => sourcePart === workbookPart)?.relationships ?? [];
  const sheets = childOoxmlElements(firstOoxmlElement(root, namespace, 'sheets'), namespace, 'sheet');
  return { entries, workbookPart, workbook, root, namespace, relations, sheets, signed: model.specialParts.signatures.length > 0 };
}

const worksheets = new WeakMap<ChartWorkbook, Map<string, ReturnType<typeof loadWorksheet>>>();
function chartSheet(source: ChartWorkbook, name: string) {
  let sheets = worksheets.get(source);
  if (!sheets) worksheets.set(source, sheets = new Map());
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
  const sheet = sheets.find((candidate: unknown) => getOoxmlAttribute(candidate, undefined, 'name')?.toLowerCase() === name.toLowerCase());
  const id = getOoxmlAttribute(sheet, OOXML_NAMESPACE.relationshipAttributes, 'id')
    ?? getOoxmlAttribute(sheet, OOXML_NAMESPACE.strictRelationshipAttributes, 'id');
  const part = relations.find(item => item.id === id && item.type.endsWith('/worksheet') && item.targetMode === 'Internal')?.resolvedTarget;
  if (!part || !entries.has(part)) throw new Error('Cannot find the chart worksheet: ' + name);
  const worksheet = parseOoxmlXml(readArchiveText(entries, part), part);
  const sheetRoot = worksheet.children.find((node: { kind: string }) => node.kind === 'element');
  const data = firstOoxmlElement(sheetRoot, namespace, 'sheetData');
  const cells = new Map<string, XmlElement>(childOoxmlElements(data, namespace, 'row').flatMap((row: unknown) =>
    childOoxmlElements(row, namespace, 'c').map((cell: unknown) => [getOoxmlAttribute(cell, undefined, 'r'), cell])));
  return { part, sheetRoot, worksheet, cells };
}

type ChartWorkbook = ReturnType<typeof readChartWorkbook>;

type ChartSourceCell = Readonly<{ value?: string | number }>;
export type ChartSourceSheet = (name: string) =>
  (row: number, column: number, edited?: string | number) => ChartSourceCell | undefined;
type ChartWorkbookSource = Uint8Array | ChartSourceSheet;

function workbookSourceSheet(source: ChartWorkbook): ChartSourceSheet {
  const { namespace, relations, entries } = source;
  const text = (node: XmlElement | undefined) => node?.children.map(item => item.value ?? '').join('') ?? '';
  const richText = (item: XmlElement | undefined) => item ? childOoxmlElements(item, namespace, undefined)
    .map((child: XmlElement) => child.name.localName === 't' ? text(child)
      : child.name.localName === 'r' ? text(firstOoxmlElement(child, namespace, 't')) : '').join('') : '';
  return name => {
    const { cells } = chartSheet(source, name);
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
          const table = parseOoxmlXml(readArchiveText(entries, part), part).children.find((node: XmlChild) => node.kind === 'element');
          if (table) return { value: richText(childOoxmlElements(table, namespace, 'si')[Number(value)]) };
        }
      }
      if ((!type || type === 'n') && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu.test(value) && Number.isFinite(Number(value))) {
        return { value: Number(value) };
      }
      return {};
    };
  };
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

export function writeChartWorkbook(bytes: Uint8Array, changes: readonly CellChange[]): Uint8Array {
  const source = readChartWorkbook(bytes);
  applyChartCells(source, changes, false);
  return writeOoxmlArchive(source.entries);
}

function applyChartCells(source: ChartWorkbook, changes: readonly CellChange[], validateOnly: boolean) {
  const { entries, workbookPart, workbook, root, namespace } = source;
  if (source.signed) throw new Error('The chart workbook is digitally signed');
  const bySheet = Map.groupBy(changes, item => item.sheet.toLowerCase());
  for (const [name, updates] of bySheet) {
    const { part, sheetRoot, worksheet, cells } = chartSheet(source, name);
    const protection = firstOoxmlElement(sheetRoot, namespace, 'sheetProtection');
    if (['1', 'true'].includes(getOoxmlAttribute(protection, undefined, 'sheet'))) throw new Error('The chart worksheet is protected: ' + name);
    for (const change of updates) {
      const cell = cells.get(change.cell);
      if (!cell || firstOoxmlElement(cell, namespace, 'f')) throw new Error('The chart source is not a writable data cell: ' + change.cell);
      if (validateOnly) continue;
      const tag = (localName: string) => ooxmlName(cell.name.prefix, localName, namespace);
      const value = { kind: 'text', value: String(change.value) };
      const isText = typeof change.value === 'string';
      setOoxmlAttribute(cell, ooxmlName('', 't', ''), isText ? 'inlineStr' : 'n');
      const replacement = { ...ooxmlElement(tag(isText ? 'is' : 'v')), children: isText ? [{
        ...ooxmlElement(tag('t')), children: [value], attributes: [{ name: ooxmlName('xml', 'space', OOXML_NAMESPACE.xml), value: 'preserve' }],
      }] : [value] };
      cell.children = cell.children.filter(node => node.kind !== 'element' || !node.name || !['v', 'is'].includes(node.name.localName));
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
