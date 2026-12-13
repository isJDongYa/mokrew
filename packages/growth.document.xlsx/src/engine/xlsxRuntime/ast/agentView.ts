import { formatXlsxCellReference, parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { inspectXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { xlsxFunctionInventory } from '../spreadsheet/functionInventory.js';
import type { XlsxRowPages } from './rowPages.js';
import { xlsxCommands, xlsxProtocol } from './contract.js';
import { cellAt, cellOffset } from './gridIndex.js';
import { sheetRange, sheetLimits } from '@mokrew/document/sheet-layout';
import type { XlsxFormulaEnvironment } from '../spreadsheet/formulaInformation.js';
import { formulaIssue, formulaSnapshot, type FormulaIssue } from '../spreadsheet/formulaSnapshot.js';
import { formulaText } from '../spreadsheet/formulaCalculation.js';
import { conditionalNumberCode } from './conditionalView.js';
import { referenceOwners } from './referenceOwners.js';
import { relationshipGraph } from './relationshipGraph.js';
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
  capabilities?: {content?:string; structuralEditing?:boolean; execution?:string; limitation?:string};
};
type Range = { reference: string; start: Coordinates; end: Coordinates };
type Structure = Fields & { id?: string; kind?: string; reference?: string };
type Worksheet = {
  pages?:XlsxRowPages;
  id: string; name: string; cells: readonly Cell[];
  rows: readonly { id: string; index: number; hidden?: boolean; height?: number; outlineLevel?: number }[];
  cellPresentations?:ReadonlyMap<string,{resolvedStyle?:{numberFormat?:{code?:string}}}>;
  protection?: {sheet?:boolean};
  opaqueSource?: boolean; dimension?: { reference: string };
  views?: readonly { pane?: Fields }[]; autoFilter?: { reference?: string };
  mergedRanges?: readonly { id: string; reference: string; topLeftCell: string }[];
  tables?: readonly (Structure & { columns?: readonly unknown[] })[];
  drawings?: readonly Structure[];
  hyperlinks?: readonly Structure[];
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
  partPath: string; conformance?: string; properties: { dateSystem: string }; calculation?: { mode?: string; calculationCompleted?: boolean };
  sheets: readonly Sheet[]; definedNames: readonly DefinedName[];
  extensions?: { features: readonly Structure[]; unknownSpreadsheetNamespaces: readonly string[];
    activeContent: readonly Structure[]; futureMetadataParts: readonly string[] };
};
type XlsxReadAst = {
  kind: 'xlsx.workbook-ast';
  workbook: Workbook;
  worksheets: ReadonlyMap<string, Worksheet>;
  sharedStrings: readonly { text?: string }[];
  numberFormatRanges?:readonly {sheetId:string;range:Range;format:{source:string}}[];
  source?: XlsxPackageSource;
  linkIndex?: Pick<XlsxPackageSource,'parts'|'relationships'>;
  parseDiagnostics?: readonly unknown[];
};

const scopes = ['overview', 'sheet', 'range', 'cell', 'search', 'names', 'tables', 'objects', 'extensions', 'package', 'diagnostics', 'capabilities', 'functions', 'references', 'syntax', 'precedents', 'dependents', 'impact'] as const;
const allowedFields = new Set(['scope', 'sheetId', 'range', 'cell', 'query', 'target', 'part', 'offset', 'limit']);
const byCell = new Set(['cell','syntax','precedents','dependents','impact']);
const scopedToSheet = new Set(['sheet', 'range', 'tables', 'objects', ...byCell]);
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
    materializedCells: worksheet?.opaqueSource ? undefined : worksheet?.cells.length,
    materializedRows: worksheet?.opaqueSource ? undefined : worksheet?.rows.length,
    grid: worksheet?.opaqueSource ? 'unreadable' : !worksheet ? 'unavailable' : sheet.capabilities?.content ?? 'available',
    ...(sheet.capabilities && {capabilities:sheet.capabilities}),
    ...((worksheet?.opaqueSource || !worksheet) && {readOnly:true}),
    ...(worksheet?.protection?.sheet && { protected:true }),
    ...(worksheet?.opaqueSource ? { opaqueSource: true } : {}),
  };
}

export function scalarValue(cell: Cell, sharedStrings: XlsxReadAst['sharedStrings']): Scalar {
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

function calculationStatus(ast: XlsxReadAst, sheet: Worksheet, cell: Cell, environment?: XlsxFormulaEnvironment):
    { resultSource?: string; calculationIssue?: FormulaIssue; effectiveFormula?: string } {
  if (!cell.formula && !cell.formulaMembership && !cell.formulaResultSource) return {};
  const hasValue = cell.content !== undefined && cell.content.kind !== 'blank';
  const resultSource = cell.formulaResultSource ?? (hasValue ? 'part-cache' : 'missing');
  const manual = ast.workbook.calculation?.mode === 'manual' && ast.workbook.calculation.calculationCompleted === false;
  const address = cell.formulaMembership?.masterCell ?? cell.reference;
  const issue: FormulaIssue | undefined = manual ? { state: hasValue ? 'cached' : 'pending', code: 'MANUAL', name: '手动重算',
    source: sheet.name + '!' + address } : 'pages' in sheet ? undefined :
    formulaIssue(formulaSnapshot(ast,environment),sheet.id + '!' + address,ast.worksheets);
  const effective = cell.formula?.role === 'follower' ? formulaText(cell) : undefined;
  return { resultSource, ...(issue ? { calculationIssue: issue } : {}),
    ...(effective ? { effectiveFormula: clipped(effective,8192) } : {}) };
}

export function formattedXlsxValue(ast: XlsxReadAst, sheet: Worksheet, cell: Cell, value = scalarValue(cell,ast.sharedStrings)) {
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (value === null) return '';
  const pending = ast.numberFormatRanges?.findLast(rule => rule.sheetId === sheet.id && insideRange(cell,rule.range));
  const code = conditionalNumberCode(ast,sheet,cell,value) ?? pending?.format.source ?? sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.numberFormat?.code;
  if (!code || cell.content?.kind === 'error') return String(value);
  try {
    return evaluateXlsxNumberFormat(value,code,{dateSystem:ast.workbook.properties.dateSystem}).text as string;
  } catch { return String(value); }
}

function cellView(cell: Cell, ast: XlsxReadAst, sheet: Worksheet, environment?: XlsxFormulaEnvironment, detail = false) {
  const scalar = scalarValue(cell, ast.sharedStrings);
  const maxValue = detail ? 32_767 : 240;
  const value = typeof scalar === 'string' ? clipped(scalar, maxValue) : scalar;
  return {
    id: cell.id, reference: cell.reference, row: cell.row, column: cell.column, present: true,
    storageType: cell.storageType, valueKind: cell.content?.kind ?? 'blank', value,
    formattedValue:clipped(formattedXlsxValue(ast,sheet,cell,scalar),maxValue),
    ...(typeof scalar === 'string' && scalar.length > maxValue ? { valueLength: scalar.length } : {}),
    ...(cell.formula ? { formula: formulaView(cell.formula, detail ? 8192 : 360) } : {}),
    formulaMembership: cell.formulaMembership,
    ...calculationStatus(ast,sheet,cell,environment),
    styleIndex: cell.styleIndex, cellMetadataIndex: cell.cellMetadataIndex, valueMetadataIndex: cell.valueMetadataIndex,
  };
}

function insideRange(item: Coordinates, range: Range) {
  return item.row >= range.start.row && item.row <= range.end.row
    && item.column >= range.start.column && item.column <= range.end.column;
}

function queryRange(reference:string): Range {
  const columns = /^([a-z]{1,3}):([a-z]{1,3})$/iu.exec(reference);
  if (columns) return parseXlsxCellRangeReference(columns[1]+'1:'+columns[2]+sheetLimits.rows) as Range;
  const rows = /^([1-9]\d*):([1-9]\d*)$/u.exec(reference);
  if (rows) return parseXlsxCellRangeReference('A'+rows[1]+':XFD'+rows[2]) as Range;
  return parseXlsxCellRangeReference(reference) as Range;
}

function *cellsInRange(worksheet: Worksheet, range: Range) {
  for (let index = cellOffset(worksheet.cells,range.start); index < worksheet.cells.length; index++) {
    const cell = worksheet.cells[index]!;
    if (cell.row > range.end.row) break;
    if (insideRange(cell, range)) yield cell;
  }
}

// For large inputs the continuation represents a physical position, not a
// match count. A no-match page can still have a continuation. Neither a
// sparse range nor a failed search needs to revisit earlier pages.
const scanBudget=16_384;
function windowPage(sheets:readonly Sheet[],ast:XlsxReadAst,offset:number,limit:number,
  environment?:XlsxFormulaEnvironment,range?:Range,needle?:string,target?:SearchTarget) {
  const items:Fields[]=[];
  let scanned=0,base=0;
  for(const sheet of sheets){
    const model=ast.worksheets.get(sheet.id);
    if(!model || model.opaqueSource)continue;
    const first=range ? cellOffset(model.cells,range.start) : 0;
    const end=range ? cellOffset(model.cells,{row:range.end.row,column:range.end.column+1}) : model.cells.length;
    for(let i=first+Math.max(0,offset-base);i<end;i++){
      if(scanned>=scanBudget || items.length>=limit)
        return {offset,items,scanned,nextOffset:base+i-first,truncated:true,continuation:'cell-index'};
      scanned++;
      const cell=model.cells[i]!;
      if(range){
        if(insideRange(cell,range))items.push(cellView(cell,ast,model,environment));
      }else{
        const value=target==='formula'?null:scalarValue(cell,ast.sharedStrings);
        const matchedValue=value!==null && String(value).toLowerCase().includes(needle!);
        const matchedFormula=target!=='value' && !!cell.formula &&
          (formulaText(cell)??cell.formula.text).toLowerCase().includes(needle!);
        if(matchedValue||matchedFormula) items.push({sheetId:sheet.id,sheetName:sheet.name,
          ...cellView(cell,ast,model,environment),matchedValue,matchedFormula});
      }
    }
    base+=Math.max(0,end-first);
  }
  return {offset,items,scanned,truncated:false,continuation:'cell-index'};
}

function *cellMatches(ast: XlsxReadAst, sheets: readonly Sheet[], query: string, target: SearchTarget) {
  const needle = query.toLowerCase();
  for (const sheet of sheets) {
    const worksheet = ast.worksheets.get(sheet.id);
    if (!worksheet || worksheet.opaqueSource) continue;
    for (const cell of worksheet.cells) {
      const value = target === 'formula' ? null : scalarValue(cell, ast.sharedStrings);
      const matchedValue = value !== null && String(value).toLowerCase().includes(needle);
      const matchedFormula = target !== 'value' && cell.formula && (formulaText(cell) ?? cell.formula.text).toLowerCase().includes(needle);
      if (matchedValue || matchedFormula) yield { sheet, worksheet, cell, matchedValue, matchedFormula: Boolean(matchedFormula) };
    }
  }
}

// Structural descriptors sometimes contain very large lists (e.g. a rule
// attached to hundreds of disjoint areas). Bound both node and text volume.
function descriptor(item: Fields) {
  let remaining = 256;
  let characters = 4096;
  let truncated = false;
  const visit = (v:unknown,depth:number):unknown => {
    remaining--;
    if (typeof v === 'string') {
      const text=clipped(v,Math.min(1024,characters));
      if (text !== v) truncated = true;
      characters -= text.length;
      return text;
    }
    if (!v || typeof v !== 'object') return v;
    if (depth > 6 || ArrayBuffer.isView(v)) {
      truncated = true;
      return undefined;
    }
    const values: unknown[] = [];
    const fields: [string,unknown][] = [];
    const array = Array.isArray(v);
    for (const key in v) {
      if (!Object.hasOwn(v,key)) continue;
      if (remaining < 1 || characters < 1 || (array && values.length >= 64)) {
        truncated = true;
        break;
      }
      const child = visit((v as Fields)[key],depth+1);
      if (array) values.push(child);
      else fields.push([key,child]);
    }
    return array ? values : Object.fromEntries(fields);
  };
  const result = visit(item,0) as Fields;
  if (truncated) result.truncated=true;
  return result;
}

function *sheetObjects(worksheet: Worksheet) {
  for (const merge of worksheet.mergedRanges ?? []) yield { kind: 'merge', ...merge };
  for (const link of worksheet.hyperlinks ?? []) {
    yield { kind:'hyperlink', linkKind:link.kind, ...pick(link,
      ['id','reference','relationshipId','target','location','activation','display','tooltip']) };
  }
  for (const drawing of worksheet.drawings ?? []) {
    yield { kind: 'drawing', drawingKind: drawing.kind, ...pick(drawing,
      ['id','name','anchor','drawingPartPath','relationshipId','chartPartPath','imagePartPath','external']),
      ...(!!drawing.resourceDiagnostic && { resourceDiagnostic:pick(drawing.resourceDiagnostic as Fields,
        ['code','message','relationshipId','partPath']) }) };
  }
  for (const note of worksheet.comments ?? []) {
    if (xlsxThreadPlaceholderId(note.author.name)) continue;
    yield { kind: 'note', id: note.id, reference: note.reference, text: clipped(note.text.text, 240), ...(note.text.text.length > 240 && {truncated:true,textLength:note.text.text.length}) };
  }
  for (const thread of worksheet.reviewConversations ?? []) {
    for (const message of thread.messages) {
      yield { kind: 'threadedComment', id: message.id, reference: thread.reference, text: clipped(message.text, 240), ...(message.text.length > 240 && {truncated:true,textLength:message.text.length}),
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

function *diagnostics(ast:XlsxReadAst, selected:Sheet|undefined, environment?:XlsxFormulaEnvironment) {
  for (const entry of ast.parseDiagnostics ?? []) {
    const detail = entry as Fields;
    if (!selected || detail.partPath === selected.partPath) {
      yield { kind:'parse', ...pick(detail,['partPath','sourceNodeId','message','code']) };
    }
  }
  for (const sheet of selected ? [selected] : ast.workbook.sheets) {
    if (ast.worksheets.get(sheet.id)?.opaqueSource) yield {kind:'unreadable',sheetId:sheet.id,partPath:sheet.partPath};
    if (!ast.worksheets.has(sheet.id)) yield {kind:'unavailable',sheetId:sheet.id,partPath:sheet.partPath,
      capabilities:sheet.capabilities};
  }
  if (ast.workbook.calculation?.mode === 'manual' && ast.workbook.calculation.calculationCompleted === false) {
    yield {kind:'manual',code:'MANUAL',state:'pending'};
    return;
  }
  if ([...ast.worksheets.values()].some(s=>s.pages)) {
    for (const sheet of ast.worksheets.values()) if(sheet.pages && (!selected || selected.id===sheet.id))
      yield {kind:'paged',sheetId:sheet.id,formulas:sheet.pages.formulas,scope:'indexed-rows',calculation:'on-demand'};
    if ([...ast.worksheets.values()].every(s=>s.pages)) return;
  }
  const snapshot=formulaSnapshot(ast,environment);
  for (const entry of snapshot.diagnostics as readonly Fields[]) {
    const detail=pick(entry,['kind','sheetId','cell','message','code','iterations','delta','tolerance','members']);
    if (!selected || entry.sheetId===selected.id || String(entry.cell).startsWith(selected.id+'!')) yield detail;
  }
  for (const key of snapshot.unavailable as readonly string[]) {
    const split=key.lastIndexOf('!');
    const sheetId=key.slice(0,split);
    if (selected && sheetId!==selected.id) continue;
    yield {kind:'formula',sheetId,cell:key.slice(split+1),...formulaIssue(snapshot,key,ast.worksheets)};
  }
}

function *workbookExtensions(workbook: Workbook) {
  const extensions = workbook.extensions;
  if (!extensions) return;
  for (const item of extensions.features) yield { kind: 'namespace', ...item,
    readOnly:true };
  for (const namespaceUri of extensions.unknownSpreadsheetNamespaces) yield { kind: 'unknown-namespace', namespaceUri, readOnly:true };
  for (const item of extensions.activeContent) yield { ...item, kind: 'active-content', feature: item.kind, readOnly:true };
  for (const partPath of extensions.futureMetadataParts) yield { kind: 'metadata-part', partPath, readOnly:true };
}

function readPackage(source: XlsxPackageSource | undefined, path: string | undefined, offset: number, limit: number) {
  if (!source) throw new Error('当前工作簿没有可读取的原始部件索引');
  const { identity, standard, workbookPart } = source;
  const graph = relationshipGraph(source.relationships);
  const summarize = (part: XlsxPackageSource['parts'][number]) => {
    const { path, contentType, declaration, incoming, representation, meta } = part;
    return { id: meta.nodeId, path, contentType, declaration, incoming, representation,
      ...(graph.cycle.has(path) && {cycleId:graph.cycle.get(path)}),
      access:representation === 'xml-ast' ? 'semantic-command' : 'read-only',
      ...(part.sourceSha256 && {sourceSha256:part.sourceSha256}),
      ...(part.compressedSha256 && {compressedSha256:part.compressedSha256}) };
  };
  if (path === undefined) return {
    identity, standard, workbookPart, signaturePartCount: source.signatureParts.length,
    cycleCount:graph.cycleCount, relationshipCount: source.relationships.length, diagnosticCount: source.diagnostics.length,
    ...pageArray(source.parts, offset, limit, summarize),
  };
  const part = source.parts.find(item => item.path === path);
  if (!part) throw new Error('当前 XLSX AST 中没有部件 ' + path);
  const outgoing = graph.outgoing.get(path) ?? source.relationships.filter(item => item.part === path);
  const relationships = [...outgoing,...(graph.incoming.get(path) ?? []).filter(item=>item.source !== path)];
  return { identity, standard, workbookPart, part: summarize(part),
    ...pageArray(relationships, offset, limit, relationship => ({
      ...relationship, direction:relationship.source === path || relationship.part === path ? 'outgoing' : 'incoming',
      target: clipped(relationship.target, 1024), resolved: clipped(relationship.resolved, 1024),
    })),
  };
}

function readSelection(ast: XlsxReadAst, request: Fields, scope: Scope, environment?: XlsxFormulaEnvironment) {
  const workbook = ast.workbook;
  const sheetIdAllowed = scopedToSheet.has(scope) || scope === 'search' || scope === 'names' || scope === 'extensions' || scope === 'diagnostics' || scope === 'references';
  const sheetId = request.sheetId === undefined ? undefined : boundedText(request.sheetId, 'sheetId', 128);
  if ((!sheetIdAllowed && sheetId !== undefined) || (scopedToSheet.has(scope) && sheetId === undefined)) {
    throw new TypeError('XLSX ' + scope + ' 读取' + (sheetIdAllowed ? '需要' : '无需') + ' sheetId');
  }
  const sheet = sheetId === undefined ? undefined : workbook.sheets.find(item => item.id === sheetId);
  if (sheetId !== undefined && !sheet) throw new Error('当前 XLSX AST 中没有工作表 ' + sheetId);
  const worksheet = sheet ? ast.worksheets.get(sheet.id) : undefined;
  if (worksheet?.opaqueSource && scope !== 'sheet' && scope !== 'names' && scope !== 'diagnostics') {
    throw new Error('当前 XLSX 工作表无法解析，不能将不可读数据作为空白返回');
  }
  const query = request.query === undefined ? undefined : boundedText(request.query, 'query', 512);
  if (scope === 'search' && query === undefined || scope !== 'search' && scope !== 'names' && query !== undefined) {
    throw new TypeError('XLSX query 用于搜索单元格或筛选定义名称，搜索需要 query');
  }
  if (scope !== 'range' && request.range !== undefined || !byCell.has(scope) && request.cell !== undefined
    || scope !== 'search' && request.target !== undefined || scope !== 'package' && request.part !== undefined) {
    throw new TypeError('XLSX range、cell、target、part 只用于各自的读取范围');
  }
  if (scope === 'cell' && (request.offset !== undefined || request.limit !== undefined)) {
    throw new TypeError('单个 XLSX 单元格读取无需分页');
  }
  const offset = boundedInteger(request.offset, 'offset', 0, Number.MAX_SAFE_INTEGER, 0);
  const limit = boundedInteger(request.limit, 'limit', 1, 100, 24);
  if (scope === 'references') {
    function* rows(){
      for (const item of referenceOwners(ast)) if (!sheetId || item.sheetId===sheetId) yield item;
    }
    return scanPage(rows(),offset,limit,descriptor);
  }
  if (scope === 'functions') return pageArray(xlsxFunctionInventory,offset,limit,item=>item);
  if (scope === 'capabilities') return { ...xlsxProtocol, ...pageArray(xlsxCommands, offset, limit, item => item) };
  if (scope === 'diagnostics') return scanPage(diagnostics(ast,sheet,environment),offset,limit,descriptor);
  if (scope === 'package') return readPackage(ast.source && ast.linkIndex ? {...ast.source,...ast.linkIndex} : ast.source,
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
    if (sheet && !worksheet) throw new Error('当前 XLSX 工作表没有可读取的单元格网格');
    const unreadable = sheet ? [] : workbook.sheets.filter(item => !ast.worksheets.has(item.id) || ast.worksheets.get(item.id)?.opaqueSource);
    const sheets=sheet?[sheet]:workbook.sheets;
    const large=sheets.reduce((count,s)=>count+(ast.worksheets.get(s.id)?.cells.length??0),0)>scanBudget;
    return { ...(unreadable.length ? { incomplete: true, unreadableSheetCount: unreadable.length,
      unreadableSheetIds:unreadable.slice(0,100).map(item=>item.id) } : {}),
      ...(large ? windowPage(sheets,ast,offset,limit,environment,undefined,query!.toLowerCase(),target) :
      scanPage(cellMatches(ast,sheets,query!,target), offset, limit, hit => ({
      sheetId: hit.sheet.id, sheetName: hit.sheet.name, ...cellView(hit.cell, ast, hit.worksheet, environment),
      matchedValue: hit.matchedValue, matchedFormula: hit.matchedFormula,
    }))) };
  }
  if (scope === 'extensions' && !sheet) {
    return scanPage(workbookExtensions(workbook), offset, limit, descriptor);
  }
  const summary = summarizeSheet(sheet!, worksheet);
  if (scope === 'sheet' && (!worksheet || worksheet.opaqueSource)) {
    return { sheet:summary, incomplete:true, offset, items:[] };
  }
  if (scope === 'sheet') return {
    sheet: summary, pane: worksheet?.views?.[0]?.pane
      && pick(worksheet.views[0].pane, ['state', 'xSplit', 'ySplit', 'topLeftCell']),
    autoFilterRange: worksheet?.autoFilter?.reference,
    ...(worksheet && !worksheet.opaqueSource ? { counts: {
      merges: worksheet.mergedRanges?.length ?? 0, tables: worksheet.tables?.length ?? 0,
      drawings: worksheet.drawings?.length ?? 0, hyperlinks:worksheet.hyperlinks?.length ?? 0, validations: worksheet.dataValidations?.length ?? 0,
      conditionalFormattingRules: worksheet.conditionalFormattingRules?.length ?? 0,
    } } : {}),
    ...pageArray(worksheet?.rows ?? [], offset, limit, row => ({
      id: row.id, row: row.index, hidden: row.hidden, height: row.height, outlineLevel: row.outlineLevel,
    })),
  };
  if (!worksheet) throw new Error('当前 XLSX 工作表没有可读取的单元格网格');
  if (scope === 'extensions') return { sheet: summary, ...pageArray(worksheet.extensions ?? [], offset, limit, descriptor) };
  if (scope === 'objects') return { sheet: summary, ...scanPage(sheetObjects(worksheet), offset, limit, descriptor) };
  if (scope === 'tables') return {
    sheet: summary, ...pageArray(worksheet.tables ?? [], offset, limit, table => ({
      ...pick(table, ['id', 'name', 'displayName', 'range', 'partPath', 'headerRowCount', 'totalsRowCount']),
      columnCount: table.columns?.length ?? 0,
    })),
  };

  const reference = boundedText(byCell.has(scope) ? request.cell : request.range, scope, 48).replace(/\$([A-Z]+|\d+)/giu, '$1');
  const range = queryRange(reference);
  if (scope === 'range') return {
    sheet: summary, range: range.reference, sparse: true,
    ...(worksheet.cells.length>scanBudget ? windowPage([sheet!],ast,offset,limit,environment,range)
      : scanPage(cellsInRange(worksheet,range),offset,limit,cell=>cellView(cell,ast,worksheet,environment))),
  };
  if (reference.includes(':')) throw new TypeError('XLSX cell 必须是单个单元格地址');
  const address = formatXlsxCellReference(range.start);
  const cell = cellAt(worksheet.cells,range.start);
  if (scope === 'syntax') {
    const source = cell?.formula && formulaText(cell);
    if (source === undefined) return {sheet:summary,address,source:null,items:[],total:0};
    try {
      const {tokens,expression} = inspectXlsxFormula(source);
      return {sheet:summary,address,source,root:expression.kind, ...pageArray(tokens,offset,limit,token=>token)};
    } catch (error) {
      return {sheet:summary,address,source,diagnostic:error instanceof Error ? error.message : 'Unsupported syntax',items:[],total:0};
    }
  }
  if (scope === 'precedents' || scope === 'dependents' || scope === 'impact') {
    // A flat page contains only row-local arithmetic and, optionally, a
    // terminal expression. Build the audit graph from the requested row
    // and each terminal instead of materializing millions of cells.
    let graphSource=ast;
    if(worksheet.pages && [...ast.worksheets.values()].every(s=>s.pages)){
      const worksheets=new Map<string,Worksheet>();
      for (const [id,sheet] of ast.worksheets) {
        const pages=sheet.pages!;
        const subset=id===sheetId ? [...pages.read(range.start.row)] : [];
        if(pages.terminal && !subset.includes(pages.terminal))subset.push(pages.terminal);
        worksheets.set(id,{...sheet,rows:[],cells:subset as unknown as Cell[]});
      }
      graphSource={...ast,worksheets};
    }
    const graph = formulaSnapshot(graphSource,environment);
    const key = sheetId + '!' + address;
    if (scope === 'precedents') return {sheet:summary,address,
      ...pageArray(graph.dependencyAreas.get(key) ?? [],offset,limit,descriptor)};
    const nodes = scope === 'impact' ? graph.affectedBy([[sheetId,address]]) : graph.dependents(sheetId,address);
    const direct = new Set(graph.dependents(sheetId,address));
    return {sheet:summary,address,...pageArray(nodes as string[],offset,limit,id=>{
      const at = id.lastIndexOf('!');
      return {sheetId:id.slice(0,at),cell:id.slice(at+1),direct:direct.has(id)};
    })};
  }
  return {
    sheet: summary,
    cell: cell ? cellView(cell, ast, worksheet, environment, true) : {
      id: sheetId + ':cell:' + address, reference: address, ...range.start,
      present: false, valueKind: 'blank', value: null,
    },
  };
}

export function readXlsxAgentView(input: unknown, selector: unknown, environment?: XlsxFormulaEnvironment) {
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
  return structuredClone({ kind: 'xlsx.ast-selection', xlsx: { scope,
    ...(ast.source?.signatureParts.length && {readOnly:true,reason:'digital-signatures'}),
    ...readSelection(ast, request, scope, environment) } });
}

// A reference attached to a conversation is a semantic read, independent of
// column width, viewport, hidden rows, or formatting in the desktop renderer.
export function readXlsxAgentSelection(ast: XlsxReadAst, request: Fields, environment?: XlsxFormulaEnvironment) {
  const worksheet = ast.worksheets.get(boundedText(request.sheet, 'sheet', 128));
  if (!worksheet || worksheet.opaqueSource) throw new Error('当前 XLSX 工作表无法读取');
  if (!Array.isArray(request.ranges) || !request.ranges.length || request.ranges.length > 64) {
    throw new RangeError('Invalid spreadsheet selection');
  }
  const ranges = request.ranges.map(item => {
    const area = typeof item === 'string' && item.length <= 48 && sheetRange(item);
    if (!area || area.sheet !== undefined) throw new RangeError('Invalid spreadsheet selection range');
    return area;
  });
  const count = ranges.reduce((n,{start,end}) => n + (end.row - start.row + 1) * (end.column - start.column + 1),0);
  if (request.materialize !== true) return {};
  if (count > 4000) return {truncated:true,cellCount:count};
  let text = '';
  for (const { start, end } of ranges) {
    if (text) text += '\n\n';
    const cells = new Map<string, Cell>();
    for (const cell of cellsInRange(worksheet, { start,end,reference:'' })) cells.set(cell.reference,cell);
    for (let row=start.row; row<=end.row; row++) {
      if (row !== start.row) text += '\n';
      for (let column=start.column; column<=end.column; column++) {
        if (column !== start.column) text += '\t';
        const cell = cells.get(formatXlsxCellReference({ row, column }));
        if (!cell) continue;
        const issue = calculationStatus(ast,worksheet,cell,environment).calculationIssue;
        const value = scalarValue(cell, ast.sharedStrings);
        const raw = issue ? '[未重算 ' + issue.name + ' ' + issue.source + ']' :
          typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value ?? '');
        text += /["\t\n\r]/u.test(raw) ? '"' + raw.replaceAll('"','""') + '"' : raw;
        if (text.length > 100_000) return { text: clipped(text,99_999), truncated: true };
      }
    }
  }
  return { text };
}
