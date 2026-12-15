import {parseXlsxFormula,visitXlsxFormula} from '@mokrew/document/xlsx/formula-language';
import { currentValidationVerdicts } from './validationView.js';
import { xlsxPivotOutline,readXlsxPivotMetadata,type XlsxPivotMetadata } from './pivotMetadataView.js';
import { pivotDateValue } from './pivotDates.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { evaluateXlsxNumberFormat } from '../spreadsheet/numberFormat.js';
import { inspectXlsxFormula } from '../spreadsheet/formulaLanguage.js';
import { analyzeWpsFormula,wpsPolicy,wpsSequenceDisplay } from '../spreadsheet/wpsCompatibility.js';
import { xlsxFunctionInventory } from '../spreadsheet/functionInventory.js';
import type { XlsxRowPages } from './rowPages.js';
import { xlsxCommands, xlsxProtocol } from './contract.js';
import { cellAt, cellOffset, groupedFormulas, rowOffset } from './gridIndex.js';
import { sheetCellWritable, type SheetProtectionRanges, sheetRange, sheetLimits } from '@mokrew/document/sheet-layout';
import type { XlsxFormulaEnvironment } from '../spreadsheet/formulaInformation.js';
import { manualCalculationPending, formulaIssue, formulaSnapshot, type FormulaIssue } from '../spreadsheet/formulaSnapshot.js';
import { formulaText } from '../spreadsheet/formulaCalculation.js';
import { conditionalMatches, conditionalNumberCode } from './conditionalView.js';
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
  | { kind: 'error'; code: string; fallbackCode?: string; errorType?:number; propagated?:boolean }
  | { kind: 'blank' };
type CellFormula = {
  kind: string; text: string; range?: { reference: string }; role?: string; sharedIndex?: number;
  masterCell?: string; masterText?: string; dynamicMetadata?: { index?: number; dynamic?: boolean; collapsed?: boolean };
  inputCell1?: string; inputCell2?: string; twoDimensional?: boolean; rowInput?: boolean;
  inactiveAttributes?: {rowInput?:boolean};
};
type Cell = CellAddress & {
  styleDiagnostic?: { code:string; value:string|number; message?:string; attribute?:string; collection?:string; index?:number };
  id: string; storageType?: string; content?: CellContent; formula?: CellFormula;
  formulaMembership?: { kind: string; masterCell: string; range: string };
  formulaResultSource?: 'calculated' | 'edited-cache' | 'derived-on-open';
  styleIndex?: number; cellMetadataIndex?: number; valueMetadataIndex?: number;
};
type Sheet = {
  specialSheet?: { views: readonly unknown[]; protection?: unknown; printSettings: unknown; bindings: readonly unknown[] };
  id: string; sheetId: number; name: string; kind: string; state?: string; position: number; partPath: string;
  capabilities?: {content?:string; structuralEditing?:boolean; execution?:string; limitation?:string};
};
type Range = { reference: string; start: Coordinates; end: Coordinates };
type Structure = Fields & { id?: string; kind?: string; reference?: string };
type ReviewMessage = {id:string;text:string;parentId?:string;personId?:string;author?:{displayName:string};createdAt?:string};
type Worksheet = {
  pages?:XlsxRowPages;
  id: string; name: string; cells: readonly Cell[];
  rows: readonly { id: string; index: number; hidden?: boolean; height?: number; customHeight?: boolean; collapsed?: boolean; outlineLevel?: number; styleIndex?:number; customFormat?:boolean }[];
  columnRanges?:readonly {min:number;max:number;styleIndex?:number; width?:number; hidden?:boolean;
    customWidth?:boolean; bestFit?:boolean; outlineLevel?:number; collapsed?:boolean}[];
  format?: {defaultColumnWidth?:number; defaultRowHeight?:number; baseColumnWidth?:number;
    zeroHeight?:boolean; outlineLevelRow?:number; outlineLevelColumn?:number};
  cellPresentations?:ReadonlyMap<string,{effectiveStyleIndex?:number; resolvedStyle?:{numberFormat?:{code?:string};protection?:{locked?:boolean;hidden?:boolean}}}>;
  protection?: {sheet?:boolean};protectedRanges?:SheetProtectionRanges;
  opaqueSource?: boolean; dimension?: { reference: string };
  views?: readonly { id?:string; pane?: Fields; selections?:readonly ViewSelection[] }[];
  customViews?: readonly {id?:string;selection?:ViewSelection}[]; autoFilter?: { reference?: string };
  mergedRanges?: readonly { id: string; reference: string; topLeftCell: string }[];
  tables?: readonly (Structure & { columns?: readonly unknown[] })[];
  drawings?: readonly Structure[];
  hyperlinks?: readonly Structure[];
  comments?: readonly { id: string; reference: string; author: { name: string }; text: { text: string } }[];
  reviewConversations?: readonly { reference: string; done: boolean;
    messages: readonly ReviewMessage[] }[];
  dataValidations?: readonly Structure[];
  conditionalFormattingRules?: readonly Structure[];
  sparklineGroups?: readonly Structure[];
  extensions?: readonly Structure[];
};
type DefinedName = { id: string; name: string; type: string; hidden?: boolean; formula: string;
  scope: { kind: string; sheetId?: string } };
type Workbook = {
  partPath: string; conformance?: string; properties: { dateSystem: string }; calculation?: { mode?: string; calculationCompleted?: boolean };
  calculationChain?: {partPath:string; omissions?:readonly {sheetId:string; count:number; first:string}[]};
  sheets: readonly Sheet[]; definedNames: readonly DefinedName[]; advancedData?:XlsxPivotMetadata;
  extensions?: { features: readonly Structure[]; unknownSpreadsheetNamespaces: readonly string[];
    activeContent: readonly Structure[]; futureMetadataParts: readonly string[] };
};
type XlsxReadAst = {
  kind: 'xlsx.workbook-ast';
  workbook: Workbook;
  worksheets: ReadonlyMap<string, Worksheet>;
  sharedStrings: readonly { text?: string; referenceCount?: number }[];
  numberFormatRanges?:readonly {sheetId:string;range:Range;format:{source:string}}[];
  textResources?: {styles:unknown; theme?:unknown};
  source?: XlsxPackageSource;
  linkIndex?: Pick<XlsxPackageSource,'parts'|'relationships'>;
  parseDiagnostics?: readonly unknown[];
};

const scopes = ['details','object','field','overview', 'sheet', 'range', 'cell', 'search', 'names', 'tables', 'objects', 'extensions', 'package', 'diagnostics', 'capabilities', 'functions', 'references', 'syntax', 'precedents', 'dependents', 'impact'] as const;
const allowedFields = new Set(['scanLimit', 'scope', 'sheetId', 'range', 'cell', 'query', 'target', 'part', 'offset', 'limit']);
const byCell = new Set(['details','cell','syntax','precedents','dependents','impact']);
const scopedToSheet = new Set(['object','sheet', 'range', 'tables', 'objects', ...byCell]);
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

export function calculationStatus(ast: XlsxReadAst, sheet: Worksheet, cell: Cell, environment?: XlsxFormulaEnvironment):
    { resultSource?: string; calculationIssue?: FormulaIssue; effectiveFormula?: string } {
  if (!cell.formula && !cell.formulaMembership && !cell.formulaResultSource) return {};
  const hasValue = cell.content !== undefined && cell.content.kind !== 'blank';
  const resultSource = cell.formulaResultSource ?? (hasValue ? 'part-cache' : 'missing');
  const manual = manualCalculationPending(ast,ast.workbook.calculation,sheet.id);
  const address = cell.formulaMembership?.masterCell ?? cell.reference;
  const issue: FormulaIssue | undefined = manual ? { state: hasValue ? 'cached' : 'pending', code: 'MANUAL', name: '手动重算',
    source: sheet.name + '!' + address } : 'pages' in sheet ? undefined :
    formulaIssue(formulaSnapshot(ast,environment),sheet.id + '!' + address,ast.worksheets);
  const effective = cell.formula?.role === 'follower' && !hiddenFormula(sheet,cell) ? formulaText(cell) : undefined;
  return { resultSource, ...(issue ? { calculationIssue: issue } : {}),
    ...(effective ? { effectiveFormula: clipped(effective,8192) } : {}) };
}

export function formattedXlsxValue(ast: XlsxReadAst, sheet: Worksheet, cell: Cell, value = scalarValue(cell,ast.sharedStrings), inheritedCode?:string) {
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
  if (value === null) return '';
  const pending = ast.numberFormatRanges?.findLast(rule => rule.sheetId === sheet.id && insideRange(cell,rule.range));
  const code = conditionalNumberCode(ast,sheet,cell,value) ?? pending?.format.source ?? inheritedCode ?? sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.numberFormat?.code;
  if (!code || cell.content?.kind === 'error') return String(value);
  try {
    return evaluateXlsxNumberFormat(value,code,{dateSystem:ast.workbook.properties.dateSystem}).text as string;
  } catch { return String(value); }
}

const providers = new Map(xlsxFunctionInventory.filter(fn=>fn.source!=='local').map(fn=>[fn.name,fn.source]));
function formulaProviders(text:string|undefined,issue?:FormulaIssue) {
  if (!text || !/(?:DDE|RTD|CUBE[A-Z]+|WEBSERVICE|STOCKHISTORY|PQSOURCE|QUERYSTRING|PY(?:THON_\w+)?)\s*\(/iu.test(text)) return;
  const found=new Set<string>();
  try {
    visitXlsxFormula(parseXlsxFormula(text),(node:{kind:string;name?:string})=>{
      if(node.kind==='call' && node.name && providers.has(node.name))found.add(node.name);
      return true;
    });
  } catch { return }
  if(!found.size)return;
  return [...found].map(name=>{
    const source=providers.get(name);
    const status=source==='blocked'?'disabled':issue?.code==='MANUAL'?'manual':
      issue?.code==='#BLOCKED!'?'missing-source':issue?'unavailable':'local';
    return {name,source,status,network:false};
  });
}

function hiddenFormula(sheet:Worksheet,cell:Cell){
  return !!(sheet.protection?.sheet && sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.protection?.hidden);
}
function cellView(cell: Cell, ast: XlsxReadAst, sheet: Worksheet, environment?: XlsxFormulaEnvironment, detail = false) {
  const scalar = scalarValue(cell, ast.sharedStrings);
  const maxValue = detail ? 32_767 : 240;
  const status=calculationStatus(ast,sheet,cell,environment);
  const visible=cell.formula && !hiddenFormula(sheet,cell);
  const lexical=visible ? status.effectiveFormula??cell.formula?.text : undefined;
  const display=detail && lexical ? wpsSequenceDisplay(lexical) : undefined;
  const compatibility=lexical ? analyzeWpsFormula(lexical).issues : [];
  const sources=formulaProviders(lexical,status.calculationIssue);
  const value = typeof scalar === 'string' ? clipped(scalar, maxValue) : scalar;
  return {
    id: cell.id, reference: cell.reference, row: cell.row, column: cell.column, present: true,
    storageType: cell.storageType, valueKind: cell.content?.kind ?? 'blank', value,
    formattedValue:clipped(formattedXlsxValue(ast,sheet,cell,scalar),maxValue),
    ...(detail && cell.content?.kind === 'sharedString' ? {sharedString:{
      index:cell.content.index, referenceCount:ast.sharedStrings[cell.content.index]?.referenceCount,
    }} : {}),
    ...(typeof scalar === 'string' && scalar.length > maxValue ? { valueLength: scalar.length } : {}),
    ...(visible ? { formula: formulaView(cell.formula!, detail ? 8192 : 360) } : {}),
    ...(detail && lexical ? {formulaForms:{stored:clipped(cell.formula!.text,8192),effective:clipped(lexical,8192),
      readable:'='+clipped(lexical,8192),...(display?{wpsDisplay:display}:{})}} : {}),
    ...(detail && cell.content?.kind==='error' && cell.content.fallbackCode ? {errorEncoding:{
      legacy:cell.content.fallbackCode,type:cell.content.errorType,propagated:cell.content.propagated}} : {}),
    formulaMembership: cell.formulaMembership,
    ...status,...(compatibility.length?{compatibility}:{}),...(sources ? {providers:sources} : {}),
    styleIndex: cell.styleIndex, cellMetadataIndex: cell.cellMetadataIndex, valueMetadataIndex: cell.valueMetadataIndex,
  };
}

function insideRange(item: Coordinates, range: Pick<Range,"start"|"end">) {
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
  environment?:XlsxFormulaEnvironment,range?:Range,needle?:string,target?:SearchTarget,budget=scanBudget) {
  const items:Fields[]=[];
  let scanned=0,base=0;
  for(const sheet of sheets){
    const model=ast.worksheets.get(sheet.id);
    if(!model || model.opaqueSource)continue;
    const first=range ? cellOffset(model.cells,range.start) : 0;
    const end=range ? cellOffset(model.cells,{row:range.end.row,column:range.end.column+1}) : model.cells.length;
    for(let i=first+Math.max(0,offset-base);i<end;i++){
      if(scanned>=budget || items.length>=limit)
        return {offset,items,scanned,scanLimit:budget,nextOffset:base+i-first,truncated:true,continuation:'cell-index'};
      scanned++;
      const cell=model.cells[i]!;
      if(range){
        if(insideRange(cell,range))items.push(cellView(cell,ast,model,environment));
      }else{
        const value=target==='formula'?null:scalarValue(cell,ast.sharedStrings);
        const matchedValue=value!==null && String(value).toLowerCase().includes(needle!);
        const matchedFormula=target!=='value' && !!cell.formula && !hiddenFormula(model,cell) &&
          (formulaText(cell)??cell.formula.text).toLowerCase().includes(needle!);
        if(matchedValue||matchedFormula) items.push({sheetId:sheet.id,sheetName:sheet.name,
          ...cellView(cell,ast,model,environment),matchedValue,matchedFormula});
      }
    }
    base+=Math.max(0,end-first);
  }
  return {offset,items,scanned,scanLimit:budget,truncated:false,continuation:'cell-index'};
}

function *cellMatches(ast: XlsxReadAst, sheets: readonly Sheet[], query: string, target: SearchTarget) {
  const needle = query.toLowerCase();
  for (const sheet of sheets) {
    const worksheet = ast.worksheets.get(sheet.id);
    if (!worksheet || worksheet.opaqueSource) continue;
    for (const cell of worksheet.cells) {
      const value = target === 'formula' ? null : scalarValue(cell, ast.sharedStrings);
      const matchedValue = value !== null && String(value).toLowerCase().includes(needle);
      const matchedFormula = target !== 'value' && cell.formula && !hiddenFormula(worksheet,cell) && (formulaText(cell) ?? cell.formula.text).toLowerCase().includes(needle);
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

// Share the workbook's local person key and name, without exposing provider IDs.
function reviewMessageFields(message:ReviewMessage) {
  return {
    ...(message.parentId && {parentId:message.parentId}),
    ...(message.personId && {personId:message.personId}),
    ...(message.author?.displayName && {author:clipped(message.author.displayName,255)}),
    ...(message.createdAt && {createdAt:message.createdAt}),
  };
}

function *sheetObjects(worksheet: Worksheet,workbook:Workbook) {
  const path=workbook.sheets.find(sheet=>sheet.id===worksheet.id)?.partPath;
  for (const pivot of xlsxPivotOutline(workbook.advancedData,path)) yield {kind:'pivot',...pivot};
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
        done: thread.done, ...reviewMessageFields(message) };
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

type ViewSelection = {activeCell:string;activeCellId:number;ranges:readonly string[];rawSqref?:string;rawActiveCell?:string};
function *selectionDiagnostics(worksheet:Worksheet|undefined,sheet:Sheet) {
  const describe=(sourceNodeId:string|undefined,selection:ViewSelection)=>({
    kind:'selection',code:'XLSX_SELECTION_ABSOLUTE',sheetId:sheet.id,partPath:sheet.partPath,sourceNodeId,
    range:selection.ranges.join(' '),raw:selection.rawSqref,rawActiveCell:selection.rawActiveCell,
    activeCell:selection.activeCell,activeCellId:selection.activeCellId,
  });
  for(const view of worksheet?.views??[])for(const selection of view.selections??[])
    if(selection.rawSqref)yield describe(view.id,selection);
  for(const view of worksheet?.customViews??[])
    if(view.selection?.rawSqref)yield describe(view.id,view.selection);
}

function *diagnostics(ast:XlsxReadAst, selected:Sheet|undefined, environment?:XlsxFormulaEnvironment) {
  if (!selected && ast.source && !ast.source.parts.some(part=>part.contentType?.endsWith('.sharedStrings+xml'))) {
    yield {kind:'package', code:'XLSX_MISSING_SHARED_STRINGS', partPath:ast.workbook.partPath,
      message:'工作簿缺少共享字符串表。可使用 workbook.compactSharedStrings 补建空表。'};
  }
  const chain = ast.workbook.calculationChain;
  for (const entry of chain?.omissions ?? []) {
    if (!selected || selected.id === entry.sheetId)
      yield {kind:'calculationChain',code:'XLSX_CALC_CHAIN_INCOMPLETE',partPath:chain!.partPath,sheetId:entry.sheetId,
        cell:entry.first,count:entry.count,message:`计算链未列出本表的 ${entry.count} 个公式单元格，可重建计算链。`};
  }
  for (const entry of ast.parseDiagnostics ?? []) {
    const detail = entry as Fields;
    if (!selected || detail.partPath === selected.partPath) {
      yield { kind:'parse', ...pick(detail,['partPath','sourceNodeId','message','code']) };
    }
  }
  for (const sheet of selected ? [selected] : ast.workbook.sheets) {
    yield* selectionDiagnostics(ast.worksheets.get(sheet.id),sheet);
    if (ast.worksheets.get(sheet.id)?.opaqueSource) yield {kind:'unreadable',sheetId:sheet.id,partPath:sheet.partPath};
    if (!ast.worksheets.has(sheet.id)) yield {kind:'unavailable',sheetId:sheet.id,partPath:sheet.partPath,
      capabilities:sheet.capabilities};
    const cells=ast.worksheets.get(sheet.id)?.cells;
    if (cells && !ast.worksheets.get(sheet.id)?.pages) for (const cell of cells) {
      const problem = cell.styleDiagnostic;
      if (problem) yield {kind:'style', code:problem.code, sheetId:sheet.id, partPath:sheet.partPath,
        cell:cell.reference, sourceNodeId:cell.id, value:problem.value, attribute:problem.attribute ?? 's',
        collection:problem.collection, index:problem.index, message:problem.message ?? '无效样式索引 ' + problem.value};
      if (ast.workbook.conformance === 'transitional' && cell.storageType === 'd')
        yield {kind:'date', code:'XLSX_TRANSITIONAL_ISO_DATE', partPath:sheet.partPath, sheetId:sheet.id, cell:cell.reference,
          message:'旧版 Transitional 模式不支持单元格类型 d。保留原件，显式重写该日期时改用序列值。'};
    }
    if (cells) for (const {formula, reference} of groupedFormulas(cells)) {
      if (formula?.kind==='dataTable' && formula.twoDimensional && formula.inactiveAttributes?.rowInput)
        yield {kind:'formula',code:'XLSX_DATA_TABLE_IGNORED_DTR',sheetId:sheet.id,partPath:sheet.partPath,
          cell:reference,range:formula.range?.reference,input1:formula.inputCell1,input2:formula.inputCell2,
          message:'双变量模拟运算表使用两个输入单元格，已忽略仅适用于单变量的 dtr 方向。'};
    }
  }
  if (manualCalculationPending(ast,ast.workbook.calculation,selected?.id)) {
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

// Field pagination uses UTF-16 offsets and never cuts a surrogate pair.
function textFragment(value:string,offset:number,limit:number) {
  if(offset>value.length || offset && /[\uDC00-\uDFFF]/u.test(value[offset]??''))
    throw new RangeError('Invalid XLSX text cursor');
  let end=Math.min(value.length,offset+limit*64);
  if(end<value.length && /[\uD800-\uDBFF]/u.test(value[end-1]!))end--;
  return {text:value.slice(offset,end),total:value.length,offset,truncated:end<value.length,
    ...(end<value.length&&{nextOffset:end})};
}

// Compare a bounded source range with stored cache records in the same AST.
// Never expose the rows, external connection data or the raw cache.
function pivotDetails(ast:XlsxReadAst,sheet:Worksheet,id:string,offset:number,limit:number,
    environment?:XlsxFormulaEnvironment) {
  const {workbook}=ast;
  const catalog=workbook.advancedData;
  const part=workbook.sheets.find(s=>s.id===sheet.id)?.partPath;
  const pivot=xlsxPivotOutline(catalog,part).find(p=>p.id===id);
  if(!pivot)return;
  const info=readXlsxPivotMetadata(catalog,workbook.sheets,{sheet:sheet.id,cell:pivot.reference?.split(':')[0]});
  if(!info || info.id!==pivot.id)return {kind:'pivot',...pivot,freshness:'unavailable'};
  const cache=catalog?.pivotCacheDefinitions?.find(c=>c.partPath===info.cache?.partPath);
  const source=cache?.source;
  const model=workbook.sheets.find(s=>s.name===source?.sheetName);
  const grid=model&&ast.worksheets.get(model.id);
  const area=typeof source?.reference==='string'&&sheetRange(source.reference);
  const rows=cache?.records?.rows;
  let scanned=0;
  function compare(){
    if(!source||source.kind!=='worksheet'||!grid||grid.opaqueSource||!area||!rows||!cache)return 'unavailable';
    const width=area.end.column-area.start.column+1;
    const height=area.end.row-area.start.row+1;
    if(width!==cache.fields.length||height!==rows.length+1)return 'stale';
    if(width*height>scanBudget)return 'over-budget';
    for(let y=0;y<height;y++)for(let x=0;x<width;x++){
      const cell=cellAt(grid.cells,{column:area.start.column+x,row:area.start.row+y});
      scanned++;
      if(cell?.formula && calculationStatus(ast,grid,cell,environment).calculationIssue)return 'unavailable';
      let current:unknown=cell?scalarValue(cell,ast.sharedStrings):null;
      const expected=y===0?cache.fields[x]?.name:rows[y-1]?.[x];
      if(y && typeof current==='number' && typeof expected==='string' &&
          (cache.fields[x]?.sharedItemTypes?.includes('d')||/^\d{4}-\d{2}-\d{2}T/u.test(expected))){
        try{current=pivotDateValue({kind:'number',value:current},workbook.properties.dateSystem).value}
        catch{return 'stale'}
      }
      if(current!==expected)return 'stale';
    }
    return 'current';
  }
  const freshness=compare();
  const dependencies=info.dependencies.map(d=>pick(d,['id','name','sheet','reference']));
  return {kind:'pivot',...pivot,cacheId:info.cache?.id,records:info.cache?.records,freshness,scanned,scanLimit:scanBudget,
    source:source&&pick(source,['kind','sheetName','reference','name']),
    slicers:info.slicers.length,timelines:info.timelines.length,charts:info.charts.length,
    ...pageArray(dependencies,offset,limit,descriptor)};
}

function objectDetails(worksheet:Worksheet,id:string,offset:number,limit:number) {
  const table=worksheet.tables?.find(t=>t.id===id);
  if(table)return {id,kind:'table',...pick(table,['name','displayName','range','partPath','headerRowCount','totalsRowCount']),
    ...pageArray(table.columns??[],offset,limit,column=>descriptor(pick(column as Fields,
      ['id','name','uniqueName','totalsRowLabel','totalsRowFunction','calculatedColumnFormula','totalsRowFormula'])))};
  const link=worksheet.hyperlinks?.find(h=>h.id===id);
  if(link)return {id,kind:'hyperlink',linkKind:link.kind,...descriptor(pick(link,
    ['reference','relationshipId','target','location','activation','display','tooltip']))};
  const merge=worksheet.mergedRanges?.find(m=>m.id===id);
  if(merge)return {id,kind:'merge',reference:merge.reference,topLeftCell:merge.topLeftCell};
  const group=worksheet.sparklineGroups?.find(g=>g.id===id);
  if(group)return {id,kind:'sparklineGroup',type:group.type,
    ...pageArray(Array.isArray(group.sparklineIds)?group.sparklineIds:[],offset,limit,v=>v)};
  const drawing=worksheet.drawings?.find(d=>d.id===id);
  if(drawing){
    const plots=(drawing.chart as {plots?:{series?:Fields[]}[]}|undefined)?.plots??[];
    function* seriesRows(){
      for(const [plot,entry] of plots.entries())for(const [index,s] of (entry.series??[]).entries()){
        const formulas=Object.fromEntries(Object.entries(s).filter(([k,v])=>k.endsWith('Formula')&&typeof v==='string'));
        yield {plot,index,...pick(s,['name','order','index']),...formulas};
      }
    }
    return {id,kind:drawing.kind,anchor:descriptor({anchor:drawing.anchor}).anchor,
      ...scanPage(seriesRows(),offset,limit,descriptor)};
  }
  const item=[...(worksheet.dataValidations??[]),...(worksheet.conditionalFormattingRules??[])].find(v=>v.id===id);
  if(item)return {id,kind:worksheet.dataValidations?.includes(item)?'dataValidation':'conditionalFormattingRule',rule:descriptor(pick(item,['type','priority','formula1','formula2','formulas','operator','allowBlank',
      'stopIfTrue','differentialStyle','showErrorMessage','errorStyle'])),
      ...pageArray(Array.isArray(item.ranges)?item.ranges:[],offset,limit,v=>v)};
  const note=worksheet.comments?.find(c=>c.id===id);
  if(note)return {id,kind:'note',reference:note.reference,...textFragment(note.text.text,offset,limit)};
  for(const thread of worksheet.reviewConversations??[]){
    const message=thread.messages.find(m=>m.id===id);
    if(message)return {id,kind:'threadedComment',reference:thread.reference,done:thread.done,...reviewMessageFields(message),...textFragment(message.text,offset,limit)};
  }
  throw new RangeError('Unknown worksheet object');
}

function cellDetails(ast:XlsxReadAst,sheet:Worksheet,point:CellAddress,cell:Cell|undefined,offset:number,limit:number,environment?:XlsxFormulaEnvironment){
  const row=sheet.rows[rowOffset(sheet.rows,point.row)];
  const rowStyle=row?.index===point.row&&row.customFormat?row.styleIndex:undefined;
  const columnStyle=sheet.columnRanges?.findLast(span=>span.min<=point.column&&span.max>=point.column)?.styleIndex;
  const presentation=sheet.cellPresentations?.get(point.reference);
  const index=cell?.styleIndex??rowStyle??columnStyle??0;
  const style=presentation?.resolvedStyle??resolveXlsxStyle(ast.textResources?.styles,ast.textResources?.theme,index);
  const protectedCell=!sheetCellWritable(!!sheet.protection?.sheet,sheet.protectedRanges??[],point.row,point.column,style?.protection?.locked!==false);
  const signed=!!ast.source?.signatureParts.length;
  const value=cell?scalarValue(cell,ast.sharedStrings):null;
  const matches=conditionalMatches(ast,sheet,cell??point,value);
  const validations:{rule:Fields;verdict:string;reason?:string;enforced:boolean}[] =
    currentValidationVerdicts(ast,sheet.id,point.reference,environment);
  const invalid=validations.some(v=>v.verdict==='invalid');
  const validation=!validations.length?'unconstrained':invalid?'invalid':
    validations.some(v=>v.verdict==='unavailable')?'unavailable':'valid';
  // A higher priority rule wins a conflict, while a lower priority rule
  // may still supply a different property. Keep source styles immutable.
  const effective:Fields={...style};
  const pending=ast.numberFormatRanges?.findLast(n=>n.sheetId===sheet.id&&insideRange(point,n.range));
  // Until compilation assigns the new style ID, expose the pending format
  // without claiming it has the ID of the inherited format.
  if (pending && pending.format.source!==style?.numberFormat?.code)
    effective.numberFormat={code:pending.format.source};
  for(const match of [...matches].reverse()) {
    for(const [name,delta] of Object.entries(match.differentialStyle??{})) {
      if (delta==null || !['font','fill','border','alignment','numberFormat','protection'].includes(name)) continue;
      const prior=effective[name];
      effective[name]=typeof delta==='object' && prior && typeof prior==='object'
        ? {...prior,...Object.fromEntries(Object.entries(delta).filter(([,v])=>v!=null))} : delta;
    }
  }
  const rules=[
    ...validations.map(({rule,verdict,reason,enforced})=>({kind:'validation',verdict,reason,enforced,
      ...pick(rule,['id','type','formula1','formula2','operator','allowBlank','showErrorMessage','errorStyle'])})),
    ...matches.map((rule:Fields)=>({kind:'conditional',...pick(rule,['id','priority','type','stopIfTrue','differentialStyle'])})),
  ];
  const merge = sheet.mergedRanges?.find(range=>insideRange(point,parseXlsxCellRangeReference(range.reference)));
  return {address:point.reference, ...(merge && {merge:{range:merge.reference,anchor:merge.topLeftCell,
      covered:merge.topLeftCell!==point.reference}}), styleSource:cell?.styleIndex!==undefined?'cell':rowStyle!==undefined?'row':
      columnStyle!==undefined?'column':'default',
    effectiveStyleIndex:presentation?.effectiveStyleIndex??index,
    style:descriptor({resolved:effective}).resolved,
    numberFormat:conditionalNumberCode(ast,sheet,cell??point,value)??pending?.format.source??style?.numberFormat?.code??'General',
    protectedCell,validation,availability:signed?'signed':protectedCell?'protected':'requires-command-check',
    ...pageArray(rules,offset,limit,descriptor)};
}

function readSelection(ast: XlsxReadAst, request: Fields, scope: Scope, environment?: XlsxFormulaEnvironment) {
  const workbook = ast.workbook;
  const budget=request.scanLimit;
  if(budget!==undefined && (typeof budget!=='number'||!Number.isSafeInteger(budget)||budget<1||budget>scanBudget||
    !['range','search','precedents','dependents','impact'].includes(scope)))throw new RangeError('Invalid XLSX scan limit');
  const sheetIdAllowed = scopedToSheet.has(scope) || scope === 'field' || scope === 'search' || scope === 'names' || scope === 'extensions' || scope === 'diagnostics' || scope === 'references';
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
  if (scope === 'search' && query === undefined || !['object','field','search','names'].includes(scope) && query !== undefined) {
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
  if(scope==='object' || scope==='field'){
    if(!query)throw new TypeError('Expected an XLSX object id in query');
    if(scope==='field'){
      if(request.target!==undefined)throw new TypeError('A named field does not take a search target');
      const name=workbook.definedNames.find(n=>n.id===query&&(!sheet||n.scope.kind==='workbook'||n.scope.sheetId===sheet.id));
      if(!name)throw new RangeError('Unknown defined name');
      return {id:name.id,name:name.name,owner:name.scope,...textFragment(name.formula,offset,limit)};
    }
    if(!worksheet)throw new RangeError('Worksheet unavailable');
    const detail=pivotDetails(ast,worksheet,query,offset,limit,environment) ?? objectDetails(worksheet,query,offset,limit);
    return {sheet:summarizeSheet(sheet!,worksheet),...detail};
  }
  if (scope === 'functions') return pageArray(xlsxFunctionInventory,offset,limit,item=>({...item,...(wpsPolicy(item.name)&&{wps:wpsPolicy(item.name)})}));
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
      ...(large || budget!==undefined ? windowPage(sheets,ast,offset,limit,environment,undefined,query!.toLowerCase(),target,budget) :
      scanPage(cellMatches(ast,sheets,query!,target), offset, limit, hit => ({
      sheetId: hit.sheet.id, sheetName: hit.sheet.name, ...cellView(hit.cell, ast, hit.worksheet, environment),
      matchedValue: hit.matchedValue, matchedFormula: hit.matchedFormula,
    }))) };
  }
  if (scope === 'extensions' && !sheet) {
    return scanPage(workbookExtensions(workbook), offset, limit, descriptor);
  }
  const summary = summarizeSheet(sheet!, worksheet);
  if (scope === 'sheet' && sheet?.specialSheet) {
    const { bindings, ...details } = sheet.specialSheet;
    return { sheet: summary, incomplete: true, ...details, ...pageArray(bindings, offset, limit, item => item) };
  }
  if (scope === 'sheet' && (!worksheet || worksheet.opaqueSource)) {
    return { sheet:summary, incomplete:true, offset, items:[] };
  }
  if (scope === 'sheet') return {
    sheet: summary, pane: worksheet?.views?.[0]?.pane
      && pick(worksheet.views[0].pane, ['state', 'xSplit', 'ySplit', 'topLeftCell']),
    autoFilterRange: worksheet?.autoFilter?.reference,
    format: pick(worksheet?.format,['baseColumnWidth','defaultColumnWidth','defaultRowHeight','zeroHeight',
      'outlineLevelRow','outlineLevelColumn']),
    columns: pageArray(worksheet?.columnRanges ?? [],offset,limit,span =>
      pick(span,['min','max','width','styleIndex','customWidth','bestFit','hidden','outlineLevel','collapsed'])),
    ...(worksheet && !worksheet.opaqueSource ? { counts: {
      merges: worksheet.mergedRanges?.length ?? 0, tables: worksheet.tables?.length ?? 0,
      drawings: worksheet.drawings?.length ?? 0, hyperlinks:worksheet.hyperlinks?.length ?? 0, validations: worksheet.dataValidations?.length ?? 0,
      conditionalFormattingRules: worksheet.conditionalFormattingRules?.length ?? 0,
    } } : {}),
    ...pageArray(worksheet?.rows ?? [], offset, limit, row => ({
      id: row.id, row: row.index, hidden: row.hidden, height: row.height, customHeight:row.customHeight,
      outlineLevel: row.outlineLevel, collapsed:row.collapsed,
    })),
  };
  if (!worksheet) throw new Error('当前 XLSX 工作表没有可读取的单元格网格');
  if (scope === 'extensions') return { sheet: summary, ...pageArray(worksheet.extensions ?? [], offset, limit, descriptor) };
  if (scope === 'objects') return { sheet: summary, ...scanPage(sheetObjects(worksheet,workbook), offset, limit, descriptor) };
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
    ...(worksheet.cells.length>scanBudget || budget!==undefined ? windowPage([sheet!],ast,offset,limit,environment,range,undefined,undefined,budget)
      : scanPage(cellsInRange(worksheet,range),offset,limit,cell=>cellView(cell,ast,worksheet,environment))),
  };
  if (reference.includes(':')) throw new TypeError('XLSX cell 必须是单个单元格地址');
  const address = formatXlsxCellReference(range.start);
  const cell = cellAt(worksheet.cells,range.start);
  if(scope==='details') return cellDetails(ast,worksheet,{...range.start,reference:address},cell,offset,limit,environment);
  if (scope === 'syntax') {
    const source = cell?.formula && !hiddenFormula(worksheet,cell) ? formulaText(cell) : undefined;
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
    const scanned=[...graphSource.worksheets.values()].reduce((n,s)=>n+s.cells.length,0);
    if(budget!==undefined && scanned>budget)throw Object.assign(new RangeError('Dependency graph exceeds the requested scan budget'),
      {code:'XLSX_READ_BUDGET',required:scanned});
    const graph = formulaSnapshot(graphSource,environment);
    const key = sheetId + '!' + address;
    if (scope === 'precedents') return {sheet:summary,address,scanned,
      ...pageArray(graph.dependencyAreas.get(key) ?? [],offset,limit,descriptor)};
    const nodes = scope === 'impact' ? graph.affectedBy([[sheetId,address]]) : graph.dependents(sheetId,address);
    const direct = new Set(graph.dependents(sheetId,address));
    return {sheet:summary,address,scanned,...pageArray(nodes as string[],offset,limit,id=>{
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
