import { formatXlsxCellReference, parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';
import type { XlsxPackageSource } from './packageSource.js';
import { xlsxThreadPlaceholderId } from '../spreadsheet/comments.js';

type Fields = Record<string, unknown>;
type Scalar = string | number | boolean | null;
type Coordinates = { row: number; column: number };
type CellAddress = Coordinates & { reference: string };
type CellContent =
  | { kind: 'number' | 'boolean' | 'string' | 'formulaString'; value: Exclude<Scalar, null> }
  | { kind: 'inlineString'; value?: { text?: string } }
  | { kind: 'sharedString'; index: number }
  | { kind: 'date'; iso: string }
  | { kind: 'error'; code: string }
  | { kind: 'blank' };
type CellFormula = {
  kind: string; text: string; range?: { reference: string }; role?: string; sharedIndex?: number;
  masterCell?: string; masterText?: string; dynamicMetadata?: { index?: number; dynamic?: boolean; collapsed?: boolean };
  inputCell1?: string; inputCell2?: string; twoDimensional?: boolean; rowInput?: boolean;
};
type Cell = CellAddress & {
  id: string; storageType?: string; content?: CellContent; formula?: CellFormula;
  formulaMembership?: { kind: string; masterCell: string; range: string };
  formulaResultSource?: 'calculated' | 'edited-cache' | 'derived-on-open';
  styleIndex?: number; cellMetadataIndex?: number; valueMetadataIndex?: number;
};
type Sheet = {
  id: string; sheetId: number; name: string; kind: string; state?: string; position: number; partPath: string;
};
type Range = { reference: string; start: Coordinates; end: Coordinates };
type Structure = Fields & { id?: string; kind?: string; reference?: string };
type Worksheet = {
  id: string; cells: readonly Cell[];
  rows: readonly { id: string; index: number; hidden?: boolean; height?: number; outlineLevel?: number }[];
  opaqueSource?: boolean; dimension?: { reference: string };
  views?: readonly { pane?: Fields }[]; autoFilter?: { reference?: string };
  mergedRanges?: readonly { id: string; reference: string; topLeftCell: string }[];
  tables?: readonly (Structure & { columns?: readonly unknown[] })[];
  drawings?: readonly Structure[];
  comments?: readonly { id: string; reference: string; author: { name: string }; text: { text: string } }[];
  reviewConversations?: readonly { reference: string; done: boolean;
    messages: readonly { id: string; text: string; parentId?: string }[] }[];
  dataValidations?: readonly Structure[];
  conditionalFormattingRules?: readonly Structure[];
  sparklineGroups?: readonly Structure[];
  extensions?: readonly Structure[];
};
type DefinedName = { id: string; name: string; type: string; hidden?: boolean; formula: string;
  scope: { kind: string; sheetId?: string } };
type Workbook = {
  partPath: string; conformance?: string; properties: { dateSystem: string }; calculation?: { mode?: string };
  sheets: readonly Sheet[]; definedNames: readonly DefinedName[];
  extensions?: { features: readonly Structure[]; unknownSpreadsheetNamespaces: readonly string[];
    activeContent: readonly Structure[]; futureMetadataParts: readonly string[] };
};
type XlsxReadAst = {
  kind: 'xlsx.workbook-ast';
  workbook: Workbook;
  worksheets: ReadonlyMap<string, Worksheet>;
  sharedStrings: readonly { text?: string }[];
  source?: XlsxPackageSource;
  parseDiagnostics?: readonly unknown[];
};

const scopes = ['overview', 'sheet', 'range', 'cell', 'search', 'names', 'tables', 'objects', 'extensions', 'package'] as const;
const allowedFields = new Set(['scope', 'sheetId', 'range', 'cell', 'query', 'target', 'part', 'offset', 'limit']);
const scopedToSheet = new Set(['sheet', 'range', 'cell', 'tables', 'objects']);
type Scope = typeof scopes[number];
type SearchTarget = 'value' | 'formula' | 'both';

function boundedInteger(value: unknown, label: string, minimum: number, maximum: number, fallback: number): number {
  if (value === undefined) return fallback;
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < minimum || value > maximum) {
    throw new RangeError('XLSX 读取参数 ' + label + ' 必须是 ' + minimum + ' 至 ' + maximum + ' 之间的整数');
  }
  return value;
}

function boundedText(value: unknown, label: string, max: number): string {
  if (typeof value !== 'string' || !value.trim() || value.length > max) {
    throw new TypeError('XLSX 读取参数 ' + label + ' 需要 1 至 ' + max + ' 个字符');
  }
  return value;
}

function clipped(text: string, max: number): string {
  if (text.length <= max) return text;
  const last = text.charCodeAt(max - 1);
  return text.slice(0, last >= 0xD800 && last <= 0xDBFF ? max - 1 : max) + '…';
}

function pick(value: Fields | undefined, keys: readonly string[]): Fields {
  return Object.fromEntries(keys.flatMap(key => value?.[key] === undefined ? [] : [[key, value[key]]]));
}

function pageArray<T, U>(items: readonly T[], offset: number, limit: number, project: (item: T) => U) {
  const end = Math.min(offset + limit, items.length);
  return { offset, total: items.length, nextOffset: end < items.length ? end : undefined,
    items: items.slice(offset, end).map(project) };
}

function scanPage<T, U>(source: Iterable<T>, offset: number, limit: number, project: (item: T) => U) {
  let index = 0;
  const items: U[] = [];
  for (const item of source) {
    if (index++ < offset) continue;
    if (items.length === limit) return { offset, nextOffset: offset + limit, items };
    items.push(project(item));
  }
  return { offset, total: index, items };
}

function summarizeSheet(sheet: Sheet, worksheet?: Worksheet) {
  return {
    id: sheet.id, sheetId: sheet.sheetId, position: sheet.position,
    name: sheet.name, kind: sheet.kind, state: sheet.state, partPath: sheet.partPath,
    dimension: worksheet?.dimension?.reference,
    materializedCells: worksheet?.cells.length,
    materializedRows: worksheet?.rows.length,
    ...(worksheet?.opaqueSource ? { opaqueSource: true } : {}),
  };
}

function scalarValue(cell: Cell, sharedStrings: XlsxReadAst['sharedStrings']): Scalar {
  const value = cell.content;
  if (!value || value.kind === 'blank') return null;
  switch (value.kind) {
    case 'sharedString': return sharedStrings[value.index]?.text ?? null;
    case 'inlineString': return value.value?.text ?? '';
    case 'date': return value.iso;
    case 'error': return value.code;
    default: return value.value;
  }
}

function formulaView(formula: CellFormula, max: number) {
  return {
    kind: formula.kind, text: clipped(formula.text, max), textLength: formula.text.length,
    role: formula.role, sharedIndex: formula.sharedIndex, masterCell: formula.masterCell,
    masterText: formula.masterText === undefined ? undefined : clipped(formula.masterText, max),
    range: formula.range?.reference, dynamicMetadata: formula.dynamicMetadata,
    inputCell1: formula.inputCell1, inputCell2: formula.inputCell2,
    twoDimensional: formula.twoDimensional, rowInput: formula.rowInput,
  };
}

function cellView(cell: Cell, ast: XlsxReadAst, detail = false) {
  const scalar = scalarValue(cell, ast.sharedStrings);
  const maxValue = detail ? 32_767 : 240;
  const value = typeof scalar === 'string' ? clipped(scalar, maxValue) : scalar;
  return {
    id: cell.id, reference: cell.reference, row: cell.row, column: cell.column, present: true,
    storageType: cell.storageType, valueKind: cell.content?.kind ?? 'blank', value,
    ...(typeof scalar === 'string' && scalar.length > maxValue ? { valueLength: scalar.length } : {}),
    ...(cell.formula ? { formula: formulaView(cell.formula, detail ? 8192 : 360) } : {}),
    formulaMembership: cell.formulaMembership,
    ...(cell.formula || cell.formulaMembership || cell.formulaResultSource ? {
      resultSource: cell.formulaResultSource ?? (cell.content && cell.content.kind !== 'blank' ? 'part-cache' : 'missing'),
    } : {}),
    styleIndex: cell.styleIndex, cellMetadataIndex: cell.cellMetadataIndex, valueMetadataIndex: cell.valueMetadataIndex,
  };
}

function insideRange(item: Coordinates, range: Range) {
  return item.row >= range.start.row && item.row <= range.end.row
    && item.column >= range.start.column && item.column <= range.end.column;
}

function *cellsInRange(worksheet: Worksheet, range: Range) {
  for (const cell of worksheet.cells) if (insideRange(cell, range)) yield cell;
}

function *cellMatches(ast: XlsxReadAst, sheets: readonly Sheet[], query: string, target: SearchTarget) {
  const needle = query.toLowerCase();
  for (const sheet of sheets) {
    const worksheet = ast.worksheets.get(sheet.id);
    if (!worksheet) continue;
    for (const cell of worksheet.cells) {
      const value = target === 'formula' ? null : scalarValue(cell, ast.sharedStrings);
      const matchedValue = value !== null && String(value).toLowerCase().includes(needle);
      const matchedFormula = target !== 'value' && cell.formula?.text.toLowerCase().includes(needle) === true;
      if (matchedValue || matchedFormula) yield { sheet, cell, matchedValue, matchedFormula };
    }
  }
}

function *sheetObjects(worksheet: Worksheet) {
  for (const merge of worksheet.mergedRanges ?? []) yield { kind: 'merge', ...merge };
  for (const drawing of worksheet.drawings ?? []) {
    yield { kind: 'drawing', drawingKind: drawing.kind, ...pick(drawing, ['id', 'name', 'anchor', 'drawingPartPath', 'external']) };
  }
  for (const note of worksheet.comments ?? []) {
    if (xlsxThreadPlaceholderId(note.author.name)) continue;
    yield { kind: 'note', id: note.id, reference: note.reference, text: clipped(note.text.text, 240) };
  }
  for (const thread of worksheet.reviewConversations ?? []) {
    for (const message of thread.messages) {
      yield { kind: 'threadedComment', id: message.id, reference: thread.reference, text: clipped(message.text, 240),
        done: thread.done, ...(message.parentId ? { parentId: message.parentId } : {}) };
    }
  }
  for (const rule of worksheet.dataValidations ?? []) {
    yield { kind: 'dataValidation', ...pick(rule, ['id', 'source', 'ranges', 'type']) };
  }
  for (const rule of worksheet.conditionalFormattingRules ?? []) {
    yield { kind: 'conditionalFormattingRule', ...pick(rule, ['id', 'ranges', 'type', 'priority']) };
  }
  for (const group of worksheet.sparklineGroups ?? []) {
    yield { kind: 'sparklineGroup', ...pick(group, ['id', 'type', 'sparklineIds']) };
  }
}

function *workbookExtensions(workbook: Workbook) {
  const extensions = workbook.extensions;
  if (!extensions) return;
  for (const item of extensions.features) yield { kind: 'namespace', ...item };
  for (const namespaceUri of extensions.unknownSpreadsheetNamespaces) yield { kind: 'unknown-namespace', namespaceUri };
  for (const item of extensions.activeContent) yield { ...item, kind: 'active-content', feature: item.kind };
  for (const partPath of extensions.futureMetadataParts) yield { kind: 'metadata-part', partPath };
}

function readPackage(source: XlsxPackageSource | undefined, path: string | undefined, offset: number, limit: number) {
  if (!source) throw new Error('当前工作簿没有可读取的原始部件索引');
  const { identity, standard, workbookPart } = source;
  const summarize = (part: XlsxPackageSource['parts'][number]) => {
    const { path, contentType, declaration, incoming, representation, meta } = part;
    return { id: meta.nodeId, path, contentType, declaration, incoming, representation };
  };
  if (path === undefined) return {
    identity, standard, workbookPart, signaturePartCount: source.signatureParts.length,
    relationshipCount: source.relationships.length, diagnosticCount: source.diagnostics.length,
    ...pageArray(source.parts, offset, limit, summarize),
  };
  const part = source.parts.find(item => item.path === path);
  if (!part) throw new Error('当前 XLSX AST 中没有部件 ' + path);
  const relationships = source.relationships.filter(item => item.source === path || item.part === path);
  return { identity, standard, workbookPart, part: summarize(part),
    ...pageArray(relationships, offset, limit, relationship => ({
      ...relationship, target: clipped(relationship.target, 1024), resolved: clipped(relationship.resolved, 1024),
    })),
  };
}

function readSelection(ast: XlsxReadAst, request: Fields, scope: Scope) {
  const workbook = ast.workbook;
  const sheetIdAllowed = scopedToSheet.has(scope) || scope === 'search' || scope === 'names' || scope === 'extensions';
  const sheetId = request.sheetId === undefined ? undefined : boundedText(request.sheetId, 'sheetId', 128);
  if ((!sheetIdAllowed && sheetId !== undefined) || (scopedToSheet.has(scope) && sheetId === undefined)) {
    throw new TypeError('XLSX ' + scope + ' 读取' + (sheetIdAllowed ? '需要' : '无需') + ' sheetId');
  }
  const sheet = sheetId === undefined ? undefined : workbook.sheets.find(item => item.id === sheetId);
  if (sheetId !== undefined && !sheet) throw new Error('当前 XLSX AST 中没有工作表 ' + sheetId);
  const worksheet = sheet ? ast.worksheets.get(sheet.id) : undefined;
  const query = request.query === undefined ? undefined : boundedText(request.query, 'query', 512);
  if (scope === 'search' && query === undefined || scope !== 'search' && scope !== 'names' && query !== undefined) {
    throw new TypeError('XLSX query 用于搜索单元格或筛选定义名称，搜索需要 query');
  }
  if (scope !== 'range' && request.range !== undefined || scope !== 'cell' && request.cell !== undefined
    || scope !== 'search' && request.target !== undefined || scope !== 'package' && request.part !== undefined) {
    throw new TypeError('XLSX range、cell、target、part 只用于各自的读取范围');
  }
  if (scope === 'cell' && (request.offset !== undefined || request.limit !== undefined)) {
    throw new TypeError('单个 XLSX 单元格读取无需分页');
  }
  const offset = boundedInteger(request.offset, 'offset', 0, Number.MAX_SAFE_INTEGER, 0);
  const limit = boundedInteger(request.limit, 'limit', 1, 100, 24);
  if (scope === 'package') return readPackage(ast.source,
    request.part === undefined ? undefined : boundedText(request.part, 'part', 2048), offset, limit);
  if (scope === 'overview') {
    return {
      partPath: workbook.partPath, conformance: workbook.conformance, dateSystem: workbook.properties.dateSystem,
      calculationMode: workbook.calculation?.mode, definedNameCount: workbook.definedNames.length,
      diagnosticCount: ast.parseDiagnostics?.length ?? 0,
      ...pageArray(workbook.sheets, offset, limit, item => summarizeSheet(item, ast.worksheets.get(item.id))),
    };
  }
  if (scope === 'names') {
    const needle = query?.toLowerCase();
    const names = workbook.definedNames.filter(name =>
      (!sheet || name.scope.kind === 'workbook' || name.scope.sheetId === sheet.id)
      && (needle === undefined || name.name.toLowerCase().includes(needle)));
    return { ...(sheet && { sheet: summarizeSheet(sheet, worksheet) }),
      ...pageArray(names, offset, limit, name => ({ ...name,
        formula: clipped(name.formula, 1024), formulaLength: name.formula.length })) };
  }
  if (scope === 'search') {
    const target = request.target ?? 'both';
    if (target !== 'value' && target !== 'formula' && target !== 'both') {
      throw new TypeError('XLSX 搜索 target 必须是 value、formula 或 both');
    }
    return scanPage(cellMatches(ast, sheet ? [sheet] : workbook.sheets, query!, target), offset, limit, hit => ({
      sheetId: hit.sheet.id, sheetName: hit.sheet.name, ...cellView(hit.cell, ast),
      matchedValue: hit.matchedValue, matchedFormula: hit.matchedFormula,
    }));
  }
  if (scope === 'extensions' && !sheet) {
    return scanPage(workbookExtensions(workbook), offset, limit, item => item);
  }
  const summary = summarizeSheet(sheet!, worksheet);
  if (scope === 'sheet') return {
    sheet: summary, pane: worksheet?.views?.[0]?.pane
      && pick(worksheet.views[0].pane, ['state', 'xSplit', 'ySplit', 'topLeftCell']),
    autoFilterRange: worksheet?.autoFilter?.reference,
    ...(worksheet ? { counts: {
      merges: worksheet.mergedRanges?.length ?? 0, tables: worksheet.tables?.length ?? 0,
      drawings: worksheet.drawings?.length ?? 0, validations: worksheet.dataValidations?.length ?? 0,
      conditionalFormattingRules: worksheet.conditionalFormattingRules?.length ?? 0,
    } } : {}),
    ...pageArray(worksheet?.rows ?? [], offset, limit, row => ({
      id: row.id, row: row.index, hidden: row.hidden, height: row.height, outlineLevel: row.outlineLevel,
    })),
  };
  if (!worksheet) throw new Error('当前 XLSX 工作表没有可读取的单元格网格');
  if (scope === 'extensions') return { sheet: summary, ...pageArray(worksheet.extensions ?? [], offset, limit, item => item) };
  if (scope === 'objects') return { sheet: summary, ...scanPage(sheetObjects(worksheet), offset, limit, item => item) };
  if (scope === 'tables') return {
    sheet: summary, ...pageArray(worksheet.tables ?? [], offset, limit, table => ({
      ...pick(table, ['id', 'name', 'displayName', 'range', 'partPath', 'headerRowCount', 'totalsRowCount']),
      columnCount: table.columns?.length ?? 0,
    })),
  };

  const reference = boundedText(scope === 'cell' ? request.cell : request.range, scope, 48).replace(/\$([A-Z]+|\d+)/giu, '$1');
  const range = parseXlsxCellRangeReference(reference) as Range;
  if (scope === 'range') return {
    sheet: summary, range: range.reference, sparse: true,
    ...scanPage(cellsInRange(worksheet, range), offset, limit, cell => cellView(cell, ast)),
  };
  if (reference.includes(':')) throw new TypeError('XLSX cell 必须是单个单元格地址');
  const address = formatXlsxCellReference(range.start);
  const cell = worksheet.cells.find(item => item.reference === address);
  return {
    sheet: summary,
    cell: cell ? cellView(cell, ast, true) : {
      id: sheetId + ':cell:' + address, reference: address, ...range.start,
      present: false, valueKind: 'blank', value: null,
    },
  };
}

export function readXlsxAgentView(input: unknown, selector: unknown) {
  const ast = input as XlsxReadAst;
  if (!ast || ast.kind !== 'xlsx.workbook-ast' || !ast.workbook || !(ast.worksheets instanceof Map)) {
    throw new TypeError('XLSX 工作簿 AST 无效');
  }
  if (!selector || typeof selector !== 'object' || Array.isArray(selector)) throw new TypeError('XLSX 读取范围必须是对象');
  const request = selector as Fields;
  const scope = scopes.find(value => value === request.scope);
  if (!scope || Object.keys(request).some(key => !allowedFields.has(key))) {
    throw new TypeError('XLSX 读取范围必须指定有效的 scope 和对应参数');
  }
  return { kind: 'xlsx.ast-selection', xlsx: { scope, ...readSelection(ast, request, scope) } };
}
