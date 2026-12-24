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
import { itemAt, isObject } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
import { missingArrayIssue, missingArrayProblem } from '../spreadsheet/missingArray.js';
import {formulaRestricted} from './protectionView.js';
import {branchSummary,gridSourceState} from './worksheetBranches.js';
import {cellFormulaBar} from '../spreadsheet/formulaPresentation.js';
import {parseXlsxFormula,visitXlsxFormula} from '@mokrew/document/xlsx/formula-language';
import { xlsxFilterVisibility } from './worksheetFilters.js';
import { pivotSubtotalRows } from '../spreadsheet/pivotSubtotalSettings.js';
import { pivotSourceRows } from '../spreadsheet/pivotDynamicSource.js';
import { effectivePivotSource } from './pivotSourceRange.js';
import { pivotCalculationRows } from '../spreadsheet/pivotCalculationSettings.js';
import { pivotFieldRows } from '../spreadsheet/pivotFieldExtensions.js';
import { controlStyleRows } from '../spreadsheet/controlStyles.js';
import { dataSourceMetadata } from './queryRefresh.js';
import { currentValidationVerdicts } from './validationView.js';
import { timelineInstant } from '../spreadsheet/timelineDate.js';
import { xlsxPivotOutline,readXlsxPivotMetadata,readXlsxTimelineDrawing,type XlsxPivotMetadata } from './pivotMetadataView.js';
import { xlsxCalendarSystem,xlsxIsoDateSerial } from '../spreadsheet/dateSerial.js';
import { pivotDateValue } from './pivotDates.js';
import { formatXlsxCellReference, parseXlsxCellRangeReference } from '@mokrew/document/xlsx/cell-reference';
import { xlsxDrawingDiagnostics } from '../spreadsheet/spreadsheetDrawing.js';
import { resolveXlsxStyle } from '../spreadsheet/styles.js';
import { formattedXlsxValue, scalarValue } from './cellDisplay.js';
export { formattedXlsxValue, scalarValue } from './cellDisplay.js';
import { readXlsxCellFormulaSyntax } from './formulaSyntax.js';
import { analyzeFormulaCompatibility,formulaPolicy,arrayFormulaDisplay } from '../compatibility/formulas.js';
import { xlsxFunctionInventory } from '../spreadsheet/functionInventory.js';
import type { XlsxRowPages } from './rowPages.js';
import { xlsxCommands, xlsxProtocol } from './contract.js';
import { cellAt, cellOffset, groupedFormulas, rowOffset } from './gridIndex.js';
import { sheetRange, sheetLimits } from '@mokrew/document/sheet-layout';
import { cellAccess,protectedRangeRows,protectedRangeSummary,sheetProtectionFlags,workbookAccess,type ProtectedRanges,type WorkbookAccess } from './protectionView.js';
import type { XlsxFormulaEnvironment } from '../spreadsheet/formulaInformation.js';
import { manualCalculationPending, formulaIssue, formulaSnapshot, type FormulaIssue } from '../spreadsheet/formulaSnapshot.js';
import { formulaText } from '../spreadsheet/formulaCalculation.js';
import { missingConditionalType } from '../spreadsheet/conditionalFormatting.js';
import { conditionalMatches, conditionalNumberCode } from './conditionalView.js';
import { formulaReferenceFindings, referenceOwners } from './referenceOwners.js';
import { relationshipGraph } from './relationshipGraph.js';
import type { XlsxPackageSource } from './packageSource.js';
import { xlsxThreadPlaceholderId } from '../spreadsheet/comments.js';

import type { XlsxWorksheetModel } from '../spreadsheet/spreadsheetTypes.js';

type Fields = Record<string, unknown>;
export type Scalar = string | number | boolean | null;
type CellContent =
  | { kind: 'number' | 'boolean' | 'string' | 'formulaString'; value: Exclude<Scalar, null>; preferredFormat?:string }
  | { kind: 'inlineString'; value?: { text?: string } }
  | { kind: 'sharedString'; index: number }
  | { kind: 'date'; iso: string }
  | { kind: 'error'; code: string; fallbackCode?: string; errorType?:number; propagated?:boolean; propagatedPresent?:boolean; subType?:number; spill?:{rows:number;columns:number} }
  | { kind: 'blank' };
type Coordinates = { row: number; column: number };
type CellAddress = Coordinates & { reference: string };
type CellFormula = {
  kind: string; text: string; range?: { reference: string }; role?: string; sharedIndex?: number;
  masterCell?: string; masterText?: string; dynamicMetadata?: { index?: number; dynamic?: boolean; collapsed?: boolean };
  inputCell1?: string; inputCell2?: string; twoDimensional?: boolean; rowInput?: boolean;
  inactiveAttributes?: {rowInput?:boolean};
};
export type Cell = CellAddress & {
  opaqueValue?: true;
  missingArray?: true;
  displayImage?: import('../compatibility/displayImages.js').DisplayImageBinding;
  metadata?: import('../spreadsheet/spreadsheetTypes.js').XlsxResolvedCellMetadataModel;
  styleDiagnostic?: { code:string; value?:string|number; message?:string; attribute?:string; collection?:string; index?:number };
  id: string; storageType?: string; content?: CellContent; formula?: CellFormula;
  formulaMembership?: { kind: string; masterCell: string; range: string };
  formulaResultSource?: 'calculated' | 'edited-cache' | 'derived-on-open';
  styleIndex?: number; cellMetadataIndex?: number; valueMetadataIndex?: number;
};
type Sheet = {
  chartDrawings?: readonly (Structure & import('../spreadsheet/spreadsheetTypes.js').XlsxWorksheetDrawing)[];
  specialSheet?: { views: readonly unknown[]; protection?: unknown; printSettings: unknown; bindings: readonly unknown[] };
  id: string; sheetId: number; name: string; kind: string; state?: string; position: number; partPath: string;
  capabilities?: {content?:string; structuralEditing?:boolean; execution?:string; limitation?:string};
};
type Range = { reference: string; start: Coordinates; end: Coordinates };
type Structure = Fields & { id?: string; kind?: string; reference?: string };
type ReviewMessage = {id:string;text:string;
  mentions?:readonly {id:string;personId:string;startIndex:number;length:number}[];parentId?:string;personId?:string;author?:{displayName:string};createdAt?:string};
type FilterSort = {reference?:string; columnSort?:boolean; richConditions?:readonly import('../spreadsheet/spreadsheetTypes.js').XlsxSortConditionModel[]};
type FilterInfo = {reference?:string; range?:string; sortState?:FilterSort; columns?:readonly {columnId:number;criteria?:Fields}[]};
function richFilterDetails(sheet:Worksheet) {
  const details:Fields[]=[];
  function collect(ownerId:string|undefined,filter?:FilterInfo,state?:FilterSort) {
    for(const column of filter?.columns??[])if(column.criteria?.kind==='rich')
      details.push({kind:'richFilterColumn',ownerId,reference:filter?.reference,columnId:column.columnId,criteria:column.criteria});
    for(const sort of [state,filter?.sortState])for(const key of sort?.richConditions??[])
      details.push({kind:'richSortCondition',ownerId,sortRange:sort?.reference,columnSort:sort?.columnSort,...key});
  }
  collect(sheet.id,sheet.autoFilter,sheet.sortState);
  for(const table of sheet.tables??[])collect(table.id,table.filter,table.sortState);
  for(const view of sheet.customViews??[])collect(view.id,view.autoFilter);
  return details;
}
export type Worksheet = {
  pages?:XlsxRowPages;
  id: string; name: string; cells: readonly Cell[];
  rows: readonly { id: string; index: number; hidden?: boolean; height?: number; dyDescent?:number; customHeight?: boolean; declaredCustomHeight?:boolean; collapsed?: boolean; outlineLevel?: number; styleIndex?:number; customFormat?:boolean }[];
  columnRanges?:readonly {min:number;max:number;styleIndex?:number; width?:number; hidden?:boolean;
    customWidth?:boolean; bestFit?:boolean; outlineLevel?:number; collapsed?:boolean}[];
  format?: {defaultColumnWidth?:number; defaultRowHeight?:number; baseColumnWidth?:number;
    zeroHeight?:boolean; customHeight?:boolean; declaredCustomHeight?:boolean; dyDescent?:number; outlineLevelRow?:number; outlineLevelColumn?:number};
  cellPresentations?:ReadonlyMap<string,{effectiveStyleIndex?:number; resolvedStyle?:{cellControl?:import('../spreadsheet/cellControls.js').CellControl;numberFormat?:{code?:string};protection?:{locked?:boolean;hidden?:boolean}}}>;
  ignoredErrors?: readonly {id:string;index:number;ranges:readonly string[];misleadingFormat?:boolean}[];
  protection?: {sheet?:boolean};protectedRanges?:ProtectedRanges;
  opaqueSource?: boolean; dimension?: { reference: string };
  views?: readonly { subtotalExtensions?:NonNullable<ReturnType<typeof import('../spreadsheet/pivotSubtotalSettings.js').pivotSubtotalSettings>['subtotalExtensions']>; id?:string; showDataTypeIcons?:boolean; pane?: import('../spreadsheet/spreadsheetTypes.js').XlsxWorksheetPaneModel; selections?:readonly ViewSelection[] }[];
  customViews?: readonly {id?:string;guid?:string;showDataTypeIcons?:boolean;selection?:ViewSelection;autoFilter?:FilterInfo}[]; autoFilter?:FilterInfo; sortState?:FilterSort;
  mergedRanges?: readonly { id: string; reference: string; topLeftCell: string }[];
  tables?: readonly (Structure & { partPath?:string; range?:string|{reference:string};
    columns?: readonly (Fields & Partial<Pick<import('../spreadsheet/table.js').WorksheetTable['columns'][number],
      'id'|'calculatedColumnFormula'|'totalsRowFormula'>>)[];
    filter?:FilterInfo; autoFilter?:FilterInfo|boolean; sortState?:FilterSort })[];
  drawings?: readonly (Structure & import('../spreadsheet/spreadsheetTypes.js').XlsxWorksheetDrawing)[];
  standaloneControls?: readonly (Structure & {control:import('../spreadsheet/worksheetFormControls.js').WorksheetControl})[];
  rowBreaks?: XlsxWorksheetModel['rowBreaks'];
  columnBreaks?: XlsxWorksheetModel['columnBreaks'];
  threadedComments?: XlsxWorksheetModel['threadedComments'];
  cellWatches?: XlsxWorksheetModel['cellWatches'];
  embeddedObjects?: readonly Structure[];
  embeddedDiagnostics?: readonly Fields[];
  background?: Structure;
  paperDrawings?: readonly Structure[];
  hyperlinks?: XlsxWorksheetModel['hyperlinks'];
  comments?: readonly { id: string; reference: string; author: { name: string }; text: { text: string } }[];
  reviewConversations?: readonly { reference?: string; done: boolean;
    messages: readonly ReviewMessage[] }[];
  dataValidations?: readonly import('../spreadsheet/spreadsheetTypes.js').XlsxDataValidationModel[];
  dataConsolidate?: import('../spreadsheet/consolidation.js').DataConsolidation;
  dataValidationCollections?: XlsxWorksheetModel['dataValidationCollections'];
  conditionalFormattingRules?: readonly import('../spreadsheet/spreadsheetTypes.js').XlsxConditionalFormattingRuleModel[];
  sparklineGroups?: XlsxWorksheetModel['sparklineGroups'];
  sparklines?: XlsxWorksheetModel['sparklines'];
  extensions?: XlsxWorksheetModel['extensions'];
};
type DefinedName = { id: string; localSheetId?:number; name: string; type: string; hidden?: boolean; formula: string;
  scope: { kind: string; sheetId?: string } };
type Workbook = WorkbookAccess & import('./queryRefresh.js').DataSources & {
  partPath: string; conformance?: string; properties: { dateSystem: '1900' | '1904' }; calculationFeatures?: readonly string[]; calculation?: { mode?: string; calculationCompleted?: boolean };
  calculationChain?: {partPath:string; opaquePayload?:true; omissions?:readonly {sheetId:string; count:number; first?:string}[]};
  sheets: readonly Sheet[]; definedNames: readonly DefinedName[]; advancedData?:XlsxPivotMetadata;
  extensions?: import('../spreadsheet/spreadsheetTypes.js').XlsxExtensionCatalogModel & {
    media?: import('../spreadsheet/mediaResources.js').XlsxMedia;
    customData?: import('../spreadsheet/customData.js').XlsxCustomData;
    surveys?: import('../spreadsheet/surveyBindings.js').SurveyBindings;
    revisionIdentifiers?: readonly (import('../spreadsheet/revisionIdentifiers.js').RevisionIdentifier & {partPath:string})[];
    sources?: import('../spreadsheet/sourceExtensions.js').SourceExtensions;
    filterBranches?: import('../spreadsheet/filterAlternates.js').FilterBranches;
    richRefresh?: import('../spreadsheet/richRefresh.js').RichRefresh;
    pivotRich?: import('../spreadsheet/pivotRichInfo.js').PivotRichInfo;
    namedViews?: import('../spreadsheet/namedSheetViews.js').NamedSheetViews;
    python?: import('../spreadsheet/pythonBindings.js').PythonBindings;
    featureBags?: import('../spreadsheet/featurePropertyBags.js').FeatureBags;
    models?: readonly import('../spreadsheet/modelArchive.js').ModelPart[];
    xmlStorage?: import('../spreadsheet/xmlStorage.js').XmlStores; xmlBindings?:readonly Structure[] };
  revisionHistory?:import('../spreadsheet/revisionHistory.js').XlsxWorkbookRevisionHistory;
};
export type XlsxReadAst = {
  kind: 'xlsx.workbook-ast';
  workbook: Workbook & import('../spreadsheet/calculationTypes.js').CalendarWorkbook;
  worksheets: ReadonlyMap<string, Worksheet & Omit<import('../spreadsheet/calculationTypes.js').CalculationSheet, 'cells'> &
    {cells:readonly (Cell & import('../spreadsheet/calculationTypes.js').CalculationCell)[]}>;
  sharedStrings: readonly { text?: string; referenceCount?: number }[];
  numberFormatRanges?:readonly {sheetId:string;range:Range;format:{source:string}}[];
  textResources?: import('../spreadsheet/styles.js').StyleResources;
  metadataCatalog?: {richValues?:{richStyles?:import('../spreadsheet/richStyles.js').XlsxRichStyles}};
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

function fieldOf<T extends object>(value:T,key:string): key is Extract<keyof T,string> {
  return Object.hasOwn(value,key);
}

function pick<T extends object>(value:T | undefined,keys:readonly string[]): Fields {
  const entries:[string,T[keyof T]][]=[];
  for (const key of keys) if (value && fieldOf(value,key) && value[key]!==undefined) entries.push([key,value[key]]);
  return Object.fromEntries(entries);
}

function pageArray<T, U>(items: readonly T[], offset: number, limit: number, project: (item: T) => U) {
  const end = Math.min(offset + limit, items.length);
  return { offset, total: items.length, nextOffset: end < items.length ? end : undefined,
    items: items.slice(offset, end).map(project) };
}

function scanPage<T, U>(source: Iterable<T, void, void>, offset: number, limit: number, project: (item: T) => U) {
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
  if (cell.missingArray) {
    const calculationIssue=missingArrayIssue(sheet.name,cell);
    return { resultSource:calculationIssue.state==='cached'?'part-cache':'missing',calculationIssue };
  }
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

const providers = new Map(xlsxFunctionInventory.filter(fn=>fn.source!=='local').map(fn=>[fn.name,fn.source]));
function formulaProviders(text:string|undefined,issue?:FormulaIssue) {
  if (!text || !/(?:CALL|REGISTER\.ID|TRANSLATE|DETECTLANGUAGE|DDE|RTD|IMAGE|CUBE[A-Z]+|WEBSERVICE|STOCKHISTORY|PQSOURCE|QUERYSTRING|PY(?:THON_\w+)?)\s*\(/iu.test(text)) return;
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
  const display=detail && lexical ? arrayFormulaDisplay(lexical) : undefined;
  const richResult=detail && !('pages' in sheet) && !status.calculationIssue && (visible ||
      cell.formulaMembership && !sheet.protection?.sheet)
    ? formulaSnapshot(ast,environment).entityResults.get(sheet.id+'!'+cell.reference) : undefined;
  const compatibility=lexical ? analyzeFormulaCompatibility(lexical).issues : [];
  const sources=formulaProviders(lexical,status.calculationIssue);
  const value = typeof scalar === 'string' ? clipped(scalar, maxValue) : scalar;
  const nativeImage=cell.metadata?.richValue?.localImage;
  const displayImage=visible ? cell.displayImage : undefined;
  const cellControl=sheet.cellPresentations?.get(cell.reference)?.resolvedStyle?.cellControl;
  const web=cell.metadata?.richValue?.webImage;
  const picture=nativeImage ?? (web?.cache && {...web.cache,alt:web.alt}) ?? displayImage?.picture;
  return {
    id: cell.id, reference: cell.reference, row: cell.row, column: cell.column, present: true,
    ...(cell.opaqueValue ? {valueEditBlocked:'opaque-content'} : {}),
    ...(cell.missingArray ? {valueEditBlocked:'missing-array-formula'} : {}),
    storageType: cell.storageType, valueKind: cell.content?.kind ?? (cell.missingArray?'unavailable':'blank'), value,
    ...(richResult?.fields ? {valueFields:{kind:richResult.kind,count:richResult.fields.size,
      names:Array.from(richResult.fieldNames?.values() ?? []).slice(0,256)}} : {}),
    ...(richResult?.iconIndex!==undefined ? {iconIndex:richResult.iconIndex} : {}),
    ...(cell.content?.kind==='number' && cell.content.preferredFormat!==undefined ? {preferredFormat:cell.content.preferredFormat} : {}),
    formattedValue:displayImage?.issue==='missing-id' ? '#REF!' : clipped(formattedXlsxValue(ast,sheet,cell,scalar),maxValue),
    ...(picture ? {cellImage:{...picture,alt:clipped(picture.alt??'',maxValue),
      storage:nativeImage?'richValue':web?.cache?'webImageCache':'displayImage',...(!nativeImage&&!web?.cache&&{mode:displayImage?.mode,...(displayImage?.derived && {derived:true})})}} : {}),
    ...(web && detail && {webImage:{index:web.index,alt:clipped(web.alt??'',maxValue),hasCache:!!web.cache,
      addressId:web.address.relationshipId,moreImagesId:web.moreImagesAddress?.relationshipId,
      sizing:web.sizing,height:web.height,width:web.width,computed:web.computed,origin:web.origin}}),
    ...(cellControl?{cellControl:{...cellControl,checked:typeof scalar==='boolean'?scalar:null}}:{}),
    ...(displayImage?.issue?{cellImageIssue:displayImage.issue}:{}),
    ...(detail && cell.content?.kind === 'sharedString' ? {sharedString:{
      index:cell.content.index, referenceCount:ast.sharedStrings[cell.content.index]?.referenceCount,
    }} : {}),
    ...(typeof scalar === 'string' && scalar.length > maxValue ? { valueLength: scalar.length } : {}),
    ...(visible && cell.formula ? { formula: formulaView(cell.formula, detail ? 8192 : 360) } : {}),
    ...(detail && lexical && cell.formula ? {formulaForms:{stored:clipped(cell.formula.text,8192),effective:clipped(lexical,8192),
      readable:'='+clipped(lexical,8192),bar:cellFormulaBar(clipped(lexical,8192),cell.formula.kind),...(display?{arrayDisplay:display}:{})}} : {}),
    ...(detail && cell.content?.kind==='error' && cell.content.fallbackCode ? {errorEncoding:{
      legacy:cell.content.fallbackCode,type:cell.content.errorType,propagated:cell.content.propagated,
      propagatedPresent:cell.content.propagatedPresent,
      ...(cell.content.subType!==undefined?{subType:cell.content.subType}:{}),
      ...(cell.content.spill?{spill:cell.content.spill}:{})}} : {}),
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
  if (columns) return parseXlsxCellRangeReference(columns[1]+'1:'+columns[2]+sheetLimits.rows);
  const rows = /^([1-9]\d*):([1-9]\d*)$/u.exec(reference);
  if (rows) return parseXlsxCellRangeReference('A'+rows[1]+':XFD'+rows[2]);
  return parseXlsxCellRangeReference(reference);
}

function *cellsInRange(worksheet: Worksheet, range: Range) {
  for (let index = cellOffset(worksheet.cells,range.start); index < worksheet.cells.length; index++) {
    const cell = itemAt(worksheet.cells, index);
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
      const cell=itemAt(model.cells, i);
      if(range){
        if(insideRange(cell,range))items.push(cellView(cell,ast,model,environment));
      }else{
        const value=target==='formula'?null:scalarValue(cell,ast.sharedStrings);
        const matchedValue=value!==null && String(value).toLowerCase().includes(needle??'');
        const matchedFormula=target!=='value' && !!cell.formula && !hiddenFormula(model,cell) &&
          (formulaText(cell)??cell.formula.text).toLowerCase().includes(needle??'');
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
function descriptor(item: object) {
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
    const array = isList(v);
    for (const key in v) {
      if (!Object.hasOwn(v,key)) continue;
      if (remaining < 1 || characters < 1 || (array && values.length >= 64)) {
        truncated = true;
        break;
      }
      const child = visit(fieldOf(v,key) ? v[key] : undefined,depth+1);
      if (array) values.push(child);
      else fields.push([key,child]);
    }
    return array ? values : Object.fromEntries(fields);
  };
  const value = visit(item,0);
  const result = isObject(value) ? value : {};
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
    ...(message.mentions?.length && {mentionCount:message.mentions.length,
      mentions:message.mentions.slice(0,16).map(({id,personId,startIndex,length})=>({id,personId,startIndex,length}))}),
  };
}

function drawingFields(drawing: Structure) {
  return pick(drawing, ['id','name','anchor','anchorSource','alt','title','crop','rotation','drawingPartPath',
    'paperSlots','compatibility','timelineName','camera','control','attachment','relationshipId','chartPartPath','imagePartPath','resourcePartPath','mimeType','external','resourceDiagnostic']);
}

function *sheetObjects(worksheet: Worksheet,workbook:Workbook) {
  const path=workbook.sheets.find(sheet=>sheet.id===worksheet.id)?.partPath;
  for (const pivot of xlsxPivotOutline(workbook.advancedData,path)) yield {kind:'pivot',...pivot};
  for (const merge of worksheet.mergedRanges ?? []) yield { kind: 'merge', ...merge };
  for (const link of worksheet.hyperlinks ?? []) {
    yield { kind:'hyperlink', linkKind:link.kind, ...pick(link,
      ['id','reference','relationshipId','target','location','activation','display','tooltip']) };
  }
  if (worksheet.background) yield { kind:'background', ...drawingFields(worksheet.background) };
  for (const drawing of worksheet.paperDrawings ?? []) {
    yield {kind:'paperDrawing', drawingKind:drawing.kind, ...drawingFields(drawing)};
  }
  for (const drawing of worksheet.drawings ?? []) {
    yield { kind: 'drawing', drawingKind: drawing.kind, ...drawingFields(drawing) };
  }
  for (const control of worksheet.standaloneControls??[]) yield {kind:'control',...drawingFields(control)};
  const bound = new Set(worksheet.drawings?.map(d=>(d.attachment)?.id));
  for (const item of worksheet.embeddedObjects ?? []) {
    if (!bound.has(item.id)) yield { ...item, kind:'embeddedObject', objectKind:item.kind };
  }
  const roots = new Set(worksheet.reviewConversations?.map(t=>t.messages[0]?.id.toUpperCase()));
  for (const note of worksheet.comments ?? []) {
    const placeholder=xlsxThreadPlaceholderId(note.author.name);
    if (placeholder && roots.has(placeholder)) continue;
    yield { ...(placeholder ? {kind:'threadFallback',readOnly:true} : {kind:'note'}), id: note.id, reference: note.reference, text: clipped(note.text.text, 240), ...(note.text.text.length > 240 && {truncated:true,textLength:note.text.text.length}) };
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

type ViewSelection = {pane?:string;activeCell:string;activeCellId:number;ranges:readonly string[];rawSqref?:string;rawActiveCell?:string};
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
  if (ast.source) {
    for (const entry of xlsxDrawingDiagnostics(ast.source)) {
      if (!selected || ast.source.relationships.some(r=>r.source===selected.partPath
          && r.resolved===entry.partPath && r.type.endsWith('/drawing'))) yield {kind:'package',...entry};
    }
  }
  if(!selected)for(const issue of ast.workbook.extensions?.xmlStorage?.issues??[])yield {kind:'package',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.customData?.issues??[])yield {kind:'package',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.pivotRich?.issues??[])yield {kind:'package',code:'XLSX_PIVOT_RICH_INFO',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.filterBranches?.issues??[])yield {kind:'package',code:'XLSX_FILTER_BRANCH',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.richRefresh?.issues??[])yield {kind:'package',code:'XLSX_RICH_REFRESH',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.sources?.issues??[])yield {kind:'package',code:'XLSX_SOURCE_EXTENSION',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.namedViews?.issues??[])yield {kind:'package',code:'XLSX_NAMED_SHEET_VIEW',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.python?.issues??[])yield {kind:'package',code:'XLSX_PYTHON',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.surveys?.issues??[])yield {kind:'package',...issue};
  if(!selected)for(const issue of ast.workbook.extensions?.featureBags?.issues??[])yield {kind:'package',...issue};
  if(!selected)for(const model of ast.workbook.extensions?.models??[]){
    if(model.state==='opaque')yield {kind:'package',partPath:model.partPath,code:'XLSX_MODEL_OPAQUE'};
    for(const command of model.commands)for(const reason of command.issues)
      yield {kind:'package',partPath:model.partPath,code:'XLSX_MODEL_ANNOTATION',script:command.script,ordinal:command.ordinal,reason};
  }
  if(!selected)for(const media of ast.workbook.extensions?.media?.items??[])if(media.issue)
    yield {kind:'package',code:'XLSX_MEDIA_RELATIONSHIP',partPath:media.sourcePart,relationshipId:media.relationshipId,
      role:media.role,reason:media.issue};
  const chain = ast.workbook.calculationChain;
  if(chain?.opaquePayload) yield {kind:'calculationChain',code:'XLSX_OPAQUE_CALCULATION_CHAIN',
    partPath:chain.partPath,message:'计算链含有附加内容，保留原始顺序。不能覆盖公式或重建计算链。'};
  if (chain) for (const entry of chain.omissions ?? []) {
    if (!selected || selected.id === entry.sheetId)
      yield {kind:'calculationChain',code:'XLSX_CALC_CHAIN_INCOMPLETE',partPath:chain.partPath,sheetId:entry.sheetId,
        cell:entry.first,count:entry.count,message:`计算链未列出本表的 ${entry.count} 个公式单元格${chain?.opaquePayload ? "。" : "，可重建计算链。"}`};
  }
  for (const entry of ast.parseDiagnostics ?? []) {
    if (!isObject(entry)) continue;
    const detail=entry;
    if (!selected || detail.partPath === selected.partPath) {
      yield { kind:'parse', ...pick(detail,['partPath','sourceNodeId','relationshipId','message','code','sheetId','cell']) };
    }
  }
  for (const sheet of selected ? [selected] : ast.workbook.sheets) {
    yield* selectionDiagnostics(ast.worksheets.get(sheet.id),sheet);
    for(const rule of ast.worksheets.get(sheet.id)?.dataValidations??[]){
      if(rule.source==='x14'&&rule.listText!==undefined)
        yield {kind:'dataValidation',code:'XLSX_VALIDATION_LIST_HOST',sheetId:sheet.id,partPath:sheet.partPath,
          sourceNodeId:rule.id,severity:'warning',
          message:'扩展有效性规则的引号列表不在宿主模式中。已保留原列表，编辑候选项时可改用基础列表及兼容分支。'};
    }
    for (const entry of ast.worksheets.get(sheet.id)?.embeddedDiagnostics ?? [])
      yield {kind:entry.code==='XLSX_OLE_RESOURCE'?'resource':'package',partPath:sheet.partPath,sheetId:sheet.id,...entry};
    for (const rule of ast.worksheets.get(sheet.id)?.conditionalFormattingRules ?? []) {
      if (!rule.type) yield {kind:'conditionalFormatting', ...missingConditionalType(rule,sheet)};
    }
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
  yield* formulaReferenceFindings(ast,selected?.id);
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
  for (const entry of snapshot.diagnostics) {
    const address=String(entry.cell??'').split('!');
    if(formulaRestricted(ast.worksheets.get(String(entry.sheetId??address[0])),address.at(-1)??''))continue;
    const detail=pick(entry,['kind','sheetId','cell','message','code','iterations','delta','tolerance','members']);
    if (!selected || entry.sheetId===selected.id || String(entry.cell).startsWith(selected.id+'!')) yield detail;
  }
  for (const key of snapshot.unavailable) {
    const split=key.lastIndexOf('!');
    const sheetId=key.slice(0,split);
    if (selected && sheetId!==selected.id) continue;
    if(formulaRestricted(ast.worksheets.get(sheetId),key.slice(split+1)))continue;
    yield {kind:'formula',sheetId,cell:key.slice(split+1),...formulaIssue(snapshot,key,ast.worksheets)};
  }
}

function *workbookExtensions(workbook: Workbook, styles:Parameters<typeof controlStyleRows>[0],sheets:Iterable<Worksheet, void, void>) {
  yield* controlStyleRows(styles);
  yield* pivotFieldRows(workbook.advancedData);
  yield* pivotCalculationRows(workbook.advancedData);
  yield* pivotSourceRows(workbook.advancedData);
  yield* pivotSubtotalRows(workbook.advancedData,sheets);
  yield* dataSourceMetadata(workbook);
  for(const cache of workbook.advancedData?.pivotCacheDefinitions??[]){
    if(cache.slicerData===undefined)continue;
    yield {kind:'pivot-cache-extension',partPath:cache.partPath,relationshipId:cache.relationshipId,cacheId:cache.cacheId,
      extensionCacheId:cache.extensionCacheId,slicerData:cache.slicerData,supportSubqueryNonVisual:cache.supportSubqueryNonVisual,
      supportSubqueryCalcMem:cache.supportSubqueryCalcMem,supportAddCalcMems:cache.supportAddCalcMems,readOnly:true};
  }
  const extensions = workbook.extensions;
  if (!extensions) return;
  for (const item of extensions.features) yield { kind: 'namespace', ...item,
    readOnly:true };
  for (const namespaceUri of extensions.unknownSpreadsheetNamespaces) yield { kind: 'unknown-namespace', namespaceUri, readOnly:true };
  for (const item of extensions.activeContent) yield { ...item, kind: 'active-content', feature: item.kind, readOnly:true };
  for (const partPath of extensions.futureMetadataParts) yield { kind: 'metadata-part', partPath, readOnly:true };
  for (const store of extensions.xmlStorage?.items??[]) yield {...store,readOnly:true,policy:'preserve-payload'};
  for (const item of extensions.xmlBindings??[]) yield item;
  for (const store of extensions.customData?.items??[]) yield {kind:'customData',...store,readOnly:true,policy:'preserve-payload'};
  if(extensions.featureBags){
    const {partPath,relationshipId,records,formats}=extensions.featureBags;
    for(const record of records)yield {kind:'featurePropertyBag',partPath,relationshipId,...record};
    for(const format of formats)yield {kind:'cellControlFormat',partPath,...format};
  }
  for(const item of extensions.revisionIdentifiers??[])
    yield {...item,readOnly:true,owner:clipped(item.owner,128),ownerNamespace:clipped(item.ownerNamespace,1024)};
  for(const item of extensions.pivotRich?.items??[])
    yield {kind:'pivot-rich-info',...item,readOnly:true,policy:'preserve-payload',network:false};
  for(const item of extensions.filterBranches?.items??[])yield {kind:'filter-branch',...item,readOnly:true};
  for(const item of extensions.richRefresh?.items??[])
    yield {kind:'rich-value-refresh',...item,readOnly:true,execution:'blocked',network:false};
  for(const item of extensions.sources?.items??[])yield {...item,readOnly:true,execution:'blocked',network:false};
  for (const {filters,...view} of extensions.namedViews?.items??[]){
    yield {kind:'named-sheet-view',...view,filterCount:filters.length,readOnly:true};
    for(const filter of filters)yield {kind:'named-sheet-filter',sheetId:view.sheetId,viewId:view.id,...filter,readOnly:true};
  }
  for (const {scripts,formulas,...part} of extensions.python?.items??[]){
    const policy={partPath:part.partPath,readOnly:true,execution:'blocked',network:false};
    yield {kind:'python-part',...part,...policy,scriptCount:scripts.length,formulaCount:formulas.length};
    for(const script of scripts)yield {kind:'python-script',...policy,...script};
    for(const formula of formulas)yield {kind:'python-reference',...policy,...formula};
  }
  for (const {questions,...survey} of extensions.surveys?.items??[]){
    yield {kind:'survey',...survey,questionCount:questions.length,readOnly:true,policy:'offline'};
    for(const [ordinal,question] of questions.entries()) yield {kind:'survey-question',surveyId:survey.id,ordinal,
      tablePart:survey.tablePart,partPath:survey.partPath,...question,readOnly:true};
  }
  for (const {commands,attributes,...model} of extensions.models??[]){
    yield {kind:'data-model',...model,commandCount:commands.length,attributeCount:attributes.length,readOnly:true,execution:'blocked'};
    for(const command of commands)yield {kind:'model-command',partPath:model.partPath,...command,readOnly:true};
    for(const attribute of attributes)yield {kind:'model-column',partPath:model.partPath,...attribute,readOnly:true};
  }
  for (const resource of extensions.media?.items??[]) yield {kind:'media',...resource,readOnly:true,
    policy:resource.external?'never-fetch':resource.issue?'preserve-payload':'internal'};
  const history=workbook.revisionHistory;
  if(history?.headers)yield {kind:'revision-headers',partPath:history.headers.partPath,readOnly:true,
    revisionId:history.headers.revisionId,batches:history.batches.length,issues:history.issues.length};
  for(const batch of history?.batches??[])yield {kind:'revision-log',partPath:batch.logPart,readOnly:true,
    relationshipId:batch.relationshipId,minRevisionId:batch.minRevisionId,maxRevisionId:batch.maxRevisionId,
    records:batch.records.length,sheetIds:batch.sheetIds};
  if(history?.usersPart)yield {kind:'revision-users',partPath:history.usersPart,readOnly:true,count:history.users.length};
}

function readPackage(source: XlsxPackageSource | undefined, path: string | undefined, offset: number, limit: number) {
  if (!source) throw new Error('当前工作簿没有可读取的原始部件索引');
  const { identity, standard, workbookPart } = source;
  const graph = relationshipGraph(source.relationships);
  const preserved=new Set(source.relationships.filter(item=>item.mode==='Internal'&&
    /^http:\/\/(?:schemas\.openxmlformats\.org\/officeDocument\/2006|purl\.oclc\.org\/ooxml\/officeDocument)\/relationships\/(?:customXml|customXmlProps|xmlMaps|tableSingleCells|revisionHeaders|revisionLog|usernames)$/u.test(item.type))
    .map(item=>item.resolved));
  const summarize = (part: XlsxPackageSource['parts'][number]) => {
    const { path, contentType, declaration, incoming, representation, meta } = part;
    return { id: meta.nodeId, path, contentType, declaration, incoming, representation,
      ...(graph.cycle.has(path) && {cycleId:graph.cycle.get(path)}),
      access:representation === 'xml-ast' && !preserved.has(path) ? 'semantic-command' : 'read-only',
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
  if(end<value.length && /[\uD800-\uDBFF]/u.test(value.charAt(end-1)))end--;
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
  const source=cache&&effectivePivotSource(ast,cache);
  const model=workbook.sheets.find(s=>s.name===source?.sheetName);
  const grid=model&&ast.worksheets.get(model.id);
  const area=typeof source?.reference==='string'&&sheetRange(source.reference);
  const rows=cache?.records?.rows;
  let scanned=0;
  function compare(){
    if(cache&&'invalid' in cache&&cache.invalid)return 'stale';
    if(!source||source.kind!=='worksheet'||!grid||grid.opaqueSource||!area||!rows||!cache)return 'unavailable';
    const width=area.end.column-area.start.column+1;
    const height=area.end.row-area.start.row+1;
    // Calculated and grouping fields can be appended to the cache without
    // occupying source columns. Compare the physical fields in source order.
    if(width*height>scanBudget||cache.fields.length>scanBudget)return 'over-budget';
    const sourceFields=cache.fields.filter(field=>field.databaseField!==false&&!field.formula);
    if(width!==sourceFields.length||height!==rows.length+1)return 'stale';
    for(let y=0;y<height;y++)for(let x=0;x<width;x++){
      const cell=cellAt(grid.cells,{column:area.start.column+x,row:area.start.row+y});
      scanned++;
      if(cell?.formula && calculationStatus(ast,grid,cell,environment).calculationIssue)return 'unavailable';
      let current:unknown=cell?scalarValue(cell,ast.sharedStrings):null;
      const field=itemAt(sourceFields, x);
      const expected=y===0?field.name:rows[y-1]?.[field.index];
      if(y && cell?.content?.kind==='date' && typeof current==='string'){
        try{current=xlsxIsoDateSerial(current,xlsxCalendarSystem(workbook))}
        catch{return 'stale'}
      }
      if(y && typeof current==='number' && typeof expected==='string' &&
          (field.sharedItemTypes?.includes('d')||/^\d{4}-\d{2}-\d{2}T/u.test(expected))){
        try{current=pivotDateValue({kind:'number',value:current},xlsxCalendarSystem(workbook)).value}
        catch{return 'stale'}
      }
      if(y && cell?.content?.kind==='error' && expected && typeof expected==='object' &&
          'code' in expected && current===expected.code)continue;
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

function readDrawing(drawing:Structure,offset:number,limit:number) {
  if(drawing.diagram){
    if (!isObject(drawing.diagram) || !isList(drawing.diagram.nodes) || !isList(drawing.diagram.connections))
      throw new Error('Invalid XLSX diagram');
    const {nodes,connections,...metadata}=drawing.diagram;
    function* items(){
      for(const point of nodes)if(isObject(point))yield {kind:'point',...point};
      for(const edge of connections)if(isObject(edge))yield {kind:'connection',...edge};
    }
    return {kind:'diagram',...descriptor(drawingFields(drawing)),
      diagram:descriptor({nodeCount:nodes.length,connectionCount:connections.length,...metadata}),
      ...scanPage(items(),offset,limit,descriptor)};
  }
  const chart=isObject(drawing.chart)?drawing.chart:undefined;
  const plots=isList(chart?.plots)?chart.plots.filter(isObject):[];
  function* seriesRows(){
    for(const [plot,entry] of plots.entries()) for (const [index,s] of (isList(entry.series) ? entry.series : []).entries()){
      if (!isObject(s)) continue;
      const formulas=Object.fromEntries(Object.entries(s).filter(([k,v])=>k.endsWith('Formula')&&typeof v==='string'));
      yield {plot,index,...pick(s,['name','order','index','dataId','ownerIndex']),...formulas,
        ...pick(s,['numberFormat','dataLabels','sparsePoints','categories','values','xValues','yValues','bubbleSizes',
          'fillColor','lineColor','shadow','pointColors','trendlines','errorBars'])};
    }
  }
  const glyph=isObject(drawing.tree)?drawing.tree:undefined;
  return {kind:drawing.kind,...descriptor(drawingFields(drawing)),
    ...(drawing.lockedCanvas?{lockedCanvas:true}:{}),
    ...(glyph&&{shape:descriptor(pick(glyph,['storage','shape','adjustments','transform','matrix','appearance','body','text']))}),
    ...(chart&&{chart:descriptor({...pick(chart,['format','title','titleSource','manualLayout','titleLayout','legend','displayBlanksAs','axes','userShapes',
        'plotVisibleOnly','hiddenSeries','hiddenCategories','builtInStyle','styleChoice','elementAppearance','dataTable','chartStyle','colorStyle']),
      plots:plots.map(p=>pick(p,['type','direction','axisIds','dataLabels','dropLines','hiLowLines','upDownBars']))})}),
    ...scanPage(seriesRows(),offset,limit,descriptor)};
}

function objectDetails(ast:XlsxReadAst,worksheet:Worksheet,id:string,offset:number,limit:number,environment?:XlsxFormulaEnvironment) {
  // The sheet descriptor deliberately caps arrays. Supply a stable route to
  // the remaining sqref entries, including lists with 8192 or more ranges.
  const ignored=worksheet.ignoredErrors?.find(record=>record.id===id);
  if(ignored){
    const {ranges,...flags}=ignored;
    return {kind:'ignoredError',...descriptor(flags),...pageArray(ranges,offset,limit,ref=>ref)};
  }
  const protectedArea=worksheet.protectedRanges?.find(record=>record.id===id);
  if(protectedArea)return {kind:'protectedRange',...protectedRangeSummary(protectedArea),
    ...pageArray(protectedArea.ranges,offset,limit,ref=>ref)};
  const table=worksheet.tables?.find(t=>t.id===id);
  if(table)return {id,kind:'table',...pick(table,['name','displayName','range','partPath','headerRowCount','totalsRowCount']),
    ...pageArray(table.columns??[],offset,limit,column=>descriptor(pick(column,
      ['id','name','uniqueName','totalsRowLabel','totalsRowFunction','calculatedColumnFormula','totalsRowFormula'])))};
  const link=worksheet.hyperlinks?.find(h=>h.id===id);
  if(link)return {id,kind:'hyperlink',linkKind:link.kind,...descriptor(pick(link,
    ['reference','relationshipId','target','location','activation','display','tooltip']))};
  const merge=worksheet.mergedRanges?.find(m=>m.id===id);
  if(merge)return {id,kind:'merge',reference:merge.reference,topLeftCell:merge.topLeftCell};
  const group=worksheet.sparklineGroups?.find(g=>g.id===id);
  if(group)return {id,kind:'sparklineGroup',...descriptor(pick(group,[
      'uid','type','minAxisType','maxAxisType','manualMin','manualMax','lineWeight',
      'dateAxis','dateAxisFormula','displayEmptyCellsAs','markers','high','low','first','last',
      'negative','displayXAxis','displayHidden','rightToLeft','colors'])),
    ...pageArray(group.sparklineIds,offset,limit,v=>v)};
  const sparkline=worksheet.sparklines?.find(item=>item.id===id);
  if(sparkline)return {id,kind:'sparkline',...descriptor(pick(sparkline,['groupId','targetCell','dataFormula','referenceState']))};
  if (worksheet.background?.id === id)
    return {kind:'background', ...descriptor(drawingFields(worksheet.background)), ...pageArray([],offset,limit,v=>v)};
  const paper = worksheet.paperDrawings?.find(d=>d.id===id);
  if (paper) return {kind:'paperDrawing', drawingKind:paper.kind, ...descriptor(drawingFields(paper)), ...pageArray([],offset,limit,v=>v)};
  const embedded=worksheet.embeddedObjects?.find(item=>item.id===id);
  if(embedded)return {...descriptor(embedded),kind:'embeddedObject',objectKind:embedded.kind,...pageArray([],offset,limit,v=>v)};
  const drawing=worksheet.drawings?.find(d=>d.id===id)??worksheet.standaloneControls?.find(d=>d.id===id);
  if(drawing){
    if(drawing.timelineName){
      const {workbook}=ast;
      const owner=workbook.sheets.find(s=>s.id===worksheet.id);
      const timeline=readXlsxTimelineDrawing(workbook.advancedData,owner?.partPath,drawing.timelineName,workbook.sheets);
      if(timeline){
        const cache=workbook.advancedData?.pivotCacheDefinitions?.find(c=>c.partPath===timeline.pivotCachePart);
        const field=cache?.fields.find(f=>f.index===timeline.fieldIndex);
        const selected=timeline.selection;
        const begin=selected?timelineInstant(selected.start):undefined;
        const end=selected?timelineInstant(selected.end):undefined;
        function* dates(){
          for(const [index,item]of(field?.sharedItems??[]).entries()){
            if(field?.sharedItemTypes?.[index]!=='d'||typeof item!=='string')continue;
            let serial: number;
            try{serial=xlsxIsoDateSerial(item,xlsxCalendarSystem(workbook))}catch{continue}
            const instant=timelineInstant(item);
            const active=begin!==undefined&&end!==undefined?instant>=begin&&instant<=end:
              timeline?.filter==='unknown'?true:undefined;
            yield {index,date:item,serial,...(timeline?.singleRange&&active!==undefined&&{selected:active})};
          }
        }
        return {kind:'timeline',...descriptor(drawingFields(drawing)),timeline:descriptor(timeline),
          ...scanPage(dates(),offset,limit,descriptor)};
      }
    }
    const camera=isObject(drawing.camera)?drawing.camera:undefined;
    if(camera && typeof camera.source==='string' && !camera.broken){
      const area=sheetRange(camera.source);
      const source=area?.sheet===undefined ? worksheet.id : ast.workbook.sheets.find(s=>s.name.toLowerCase()===area.sheet?.toLowerCase())?.id;
      const model=source && ast.worksheets.get(source);
      if(area && model && !model.opaqueSource){
        const range={start:area.start,end:area.end,reference:camera.source};
        return {kind:drawing.kind,...descriptor(drawingFields(drawing)),sourceSheetId:model.id,
          ...scanPage(cellsInRange(model,range),offset,limit,cell=>cellView(cell,ast,model,environment))};
      }
    }
    return readDrawing(drawing,offset,limit);
  }
  const item=[...(worksheet.dataValidations??[]),...(worksheet.conditionalFormattingRules??[])].find(v=>v.id===id);
  const collection=item && 'source' in item ? worksheet.dataValidationCollections?.[item.source] : undefined;
  if(item)return {id,kind:worksheet.dataValidations?.some(rule=>rule===item)?'dataValidation':'conditionalFormattingRule',...(collection ?
        {collection:descriptor(collection)} : {}),
      rule:descriptor(pick(item,['type','source','priority','formula1','formula2','listText','formulas','operator','allowBlank',
      'stopIfTrue','dxfId','linkedDataBarId','differentialStyle','visual','rank','percent','bottom','showErrorMessage','showInputMessage','showDropDown','errorStyle'])),
      ...pageArray(item.ranges,offset,limit,v=>v)};
  const note=worksheet.comments?.find(c=>c.id===id);
  if(note){
    const placeholder=xlsxThreadPlaceholderId(note.author.name);
    if(placeholder && worksheet.reviewConversations?.some(t=>t.messages[0]?.id.toUpperCase()===placeholder))
      throw new RangeError('Use the corresponding worksheet thread');
    return {id,...(placeholder ? {kind:'threadFallback',readOnly:true} : {kind:'note'}),
      reference:note.reference,...textFragment(note.text.text,offset,limit)};
  }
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
  const access=cellAccess(ast,sheet,point,style?.protection?.locked!==false);
  const value=cell?scalarValue(cell,ast.sharedStrings):null;
  const matches=conditionalMatches(ast,sheet,cell??point,value);
  const validations =
    currentValidationVerdicts(ast,sheet.id,point.reference,environment);
  const invalid=validations.some(v=>v.verdict==='invalid');
  const validation=!validations.length?'unconstrained':invalid?'invalid':
    validations.some(v=>v.verdict==='unavailable')?'unavailable':'valid';
  // A higher priority rule wins a conflict, while a lower priority rule
  // may still supply a different property. Keep source styles immutable.
  const definedStyleFields=(delta:Fields)=>Object.fromEntries(Object.entries(delta).filter(([,v])=>v!=null));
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
      effective[name]=isObject(delta) && prior && typeof prior==='object'
        ? {...prior,...definedStyleFields(delta)} : delta;
    }
  }
  const rules=[
    ...validations.map(({rule,verdict,reason,enforced})=>({kind:'validation',verdict,reason,enforced,
      ...pick({...rule},['id','source','type','formula1','formula2','listText','operator','allowBlank','showErrorMessage','errorStyle'])})),
    ...matches.map((rule:Fields)=>({kind:'conditional',...pick(rule,['id','priority','type','formulas','stopIfTrue','dxfId','differentialStyle','activeVisual'])})),
  ];
  const merge = sheet.mergedRanges?.find(range=>insideRange(point,parseXlsxCellRangeReference(range.reference)));
  // Keep field reads paged and avoid expanding referenced graphs or duplicating media bytes.
  const rich = cell?.metadata?.richValue;
  const fields = cell && rich && !hiddenFormula(sheet,cell) ? pageArray(rich.entries,offset,limit,entry=>
    descriptor(entry.visibility.excludeFromFile ? {index:entry.index,key:entry.key,excluded:true}
      : {index:entry.index,key:entry.key,valueType:entry.valueType,value:entry.value,visibility:entry.visibility})) : undefined;
  const catalog = ast.metadataCatalog?.richValues?.richStyles;
  const binding = fields && rich && catalog?.bindings[rich.index];
  const richStyles = binding && catalog ? {
    partPath:catalog.partPath, bagIndex:binding.bagIndex, stylesPart:catalog.stylesPart,
    ...pageArray(binding.links, offset, limit, ({key,styleIndex}) => {
      const style = itemAt(catalog.styles, styleIndex);
      return descriptor({key,styleIndex,properties:style.properties,
        ...(style.dxfId !== undefined && {dxfId:style.dxfId,differentialFormat:style.differentialFormat})});
    }),
  } : undefined;
  return {address:point.reference, ...(richStyles && {richStyles}), ...(fields && {richFields:fields}), ...(merge && {merge:{range:merge.reference,anchor:merge.topLeftCell,
      covered:merge.topLeftCell!==point.reference}}), styleSource:cell?.styleIndex!==undefined?'cell':rowStyle!==undefined?'row':
      columnStyle!==undefined?'column':'default',
    effectiveStyleIndex:presentation?.effectiveStyleIndex??index,
    style:descriptor({resolved:effective}).resolved,
    numberFormat:conditionalNumberCode(ast,sheet,cell??point,value)??pending?.format.source??style?.numberFormat?.code??'General',
    // The cell content may still be the file's cached result. Rule
    // decisions are derived anew from the active AST (also without preview).
    ...(rules.length || sheet.conditionalFormattingRules?.length ? {
      ruleEvaluationSource:'current-ast',
      cellValueSource:cell ? cell.formulaResultSource ?? (cell.formula || cell.formulaMembership
        ? cell.content && cell.content.kind!=='blank' ? 'part-cache' : 'missing' : 'literal') : 'blank',
    } : {}),
    ...access,validation,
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
  const worksheet:Worksheet|undefined = sheet ? ast.worksheets.get(sheet.id) : undefined;
  const part=sheet&&ast.source?.xmlParts.get(sheet.partPath);
  if (worksheet?.opaqueSource && scope !== 'sheet' && scope !== 'names' && scope !== 'diagnostics') {
    throw Object.assign(new Error('当前 XLSX 工作表无法解析，不能将不可读数据作为空白返回'),{code:'XLSX_OPAQUE_SHEET',state:gridSourceState(part,worksheet)});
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
    if(sheet?.chartDrawings){
      const drawing=sheet.chartDrawings.find(d=>d.id===query);
      if(!drawing)throw new RangeError('Unknown chart sheet drawing');
      return {sheet:summarizeSheet(sheet),...readDrawing(drawing,offset,limit)};
    }
    if(!sheet || !worksheet)throw new RangeError('Worksheet unavailable');
    const detail=pivotDetails(ast,worksheet,query,offset,limit,environment) ?? objectDetails(ast,worksheet,query,offset,limit,environment);
    return {sheet:summarizeSheet(sheet,worksheet),...detail};
  }
  if (scope === 'functions') return pageArray(xlsxFunctionInventory,offset,limit,item=>({...item,...(formulaPolicy(item.name)&&{external:formulaPolicy(item.name)})}));
  if (scope === 'capabilities') return { ...xlsxProtocol, ...pageArray(xlsxCommands, offset, limit, item => item) };
  if (scope === 'diagnostics') return scanPage(diagnostics(ast,sheet,environment),offset,limit,descriptor);
  if (scope === 'package') return readPackage(ast.source && ast.linkIndex ? {...ast.source,...ast.linkIndex} : ast.source,
    request.part === undefined ? undefined : boundedText(request.part, 'part', 2048), offset, limit);
  if (scope === 'overview') {
    const knownFonts=(ast.textResources?.styles)?.knownFonts;
    return {
      ...workbookAccess(workbook),
      partPath: workbook.partPath, conformance: workbook.conformance, dateSystem: workbook.properties.dateSystem,
      ...(knownFonts !== undefined && {knownFonts}),
      ...(workbook.calculationFeatures && {calculationFeatures:pageArray(workbook.calculationFeatures,offset,limit,
        name=>({name:clipped(name,1024),length:name.length}))}),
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
  if (scope === 'search' && query!==undefined) {
    const target = request.target ?? 'both';
    if (target !== 'value' && target !== 'formula' && target !== 'both') {
      throw new TypeError('XLSX 搜索 target 必须是 value、formula 或 both');
    }
    if (sheet && !worksheet) throw new Error('当前 XLSX 工作表没有可读取的单元格网格');
    const unreadable = sheet ? [] : workbook.sheets.filter(item => !ast.worksheets.has(item.id) || ast.worksheets.get(item.id)?.opaqueSource);
    const sheets:readonly Sheet[]=sheet?[sheet]:workbook.sheets;
    const large=sheets.reduce<number>((count,s)=>count+(ast.worksheets.get(s.id)?.cells.length??0),0)>scanBudget;
    return { ...(unreadable.length ? { incomplete: true, unreadableSheetCount: unreadable.length,
      unreadableSheetIds:unreadable.slice(0,100).map(item=>item.id) } : {}),
      ...(large || budget!==undefined ? windowPage(sheets,ast,offset,limit,environment,undefined,query.toLowerCase(),target,budget) :
      scanPage(cellMatches(ast,sheets,query,target), offset, limit, hit => ({
      sheetId: hit.sheet.id, sheetName: hit.sheet.name, ...cellView(hit.cell, ast, hit.worksheet, environment),
      matchedValue: hit.matchedValue, matchedFormula: hit.matchedFormula,
    }))) };
  }
  if (scope === 'extensions' && !sheet) {
    return scanPage(workbookExtensions(workbook,ast.textResources?.styles,ast.worksheets.values()), offset, limit, descriptor);
  }
  if (!sheet || !sheetId) throw new Error('Worksheet unavailable');
  const branches=scope==='sheet'||scope==='cell'||scope==='range'?branchSummary(part):undefined;
  const summary = {...summarizeSheet(sheet,worksheet),...(branches&&{branches})};
  if (scope === 'sheet' && sheet?.specialSheet) {
    const { bindings, protection, ...details } = sheet.specialSheet;
    return { sheet: summary, incomplete: true, ...details, ...(protection?{protection:sheetProtectionFlags(protection)}:{}),
      ...pageArray(bindings, offset, limit, item => item) };
  }
  if (scope === 'sheet' && (!worksheet || worksheet.opaqueSource)) {
    return { sheet:summary, incomplete:true, offset, items:[] };
  }
  const visibility=scope==='sheet'&&worksheet&&!worksheet.pages?xlsxFilterVisibility(worksheet):undefined;
  const protectedRanges=scope==='sheet'
    ? scanPage(protectedRangeRows(worksheet?.protectedRanges??[]),offset,limit,item=>item) : undefined;
  if (protectedRanges) return {
    protection:sheetProtectionFlags(worksheet?.protection),protectedRanges,
    sheet: summary, pane: worksheet?.views?.[0]?.pane
      && pick(worksheet.views[0].pane, ['state', 'xSplit', 'ySplit', 'topLeftCell']),
    views:pageArray(worksheet?.views ?? [],offset,limit,v=>({
      ...pick(v,['id','workbookViewId','showDataTypeIcons','topLeftCell',
        'view','zoomScale','zoomScaleNormal','zoomScalePageLayoutView','zoomScaleSheetLayoutView']),
      ...(v.pane && {pane:pick(v.pane,['state','xSplit','ySplit','topLeftCell','activePane'])}),
      ...(v.selections?.length && {selections:v.selections.map(s=>({
        pane:s.pane??'topLeft',activeCell:s.activeCell,activeCellId:s.activeCellId,
        activeRange:s.ranges[s.activeCellId],rangeCount:s.ranges.length,ranges:s.ranges.slice(0,16),
      }))}),
    })),
    customViews:pageArray(worksheet?.customViews ?? [],offset,limit,v=>pick(v,['id','guid','showDataTypeIcons'])),
    autoFilterRange: worksheet?.autoFilter?.reference,
    ...(worksheet?.dataConsolidate && {dataConsolidate:{
      function:worksheet.dataConsolidate.function, startLabels:worksheet.dataConsolidate.startLabels,
      topLabels:worksheet.dataConsolidate.topLabels, link:worksheet.dataConsolidate.link,
      ...(worksheet.dataConsolidate.xmlSpace!==undefined && {xmlSpace:worksheet.dataConsolidate.xmlSpace}),
      ...pageArray(worksheet.dataConsolidate.refs,offset,limit,source=>({...source})),
    }}),
    ...(worksheet?.ignoredErrors?.length && {ignoredErrors:pageArray(worksheet.ignoredErrors,offset,limit,
      rule=>({...descriptor(rule),rangeCount:rule.ranges.length}))}),
    format: pick(worksheet?.format,['baseColumnWidth','defaultColumnWidth','defaultRowHeight','zeroHeight',
      'dyDescent','customHeight','declaredCustomHeight',
      'outlineLevelRow','outlineLevelColumn']),
    columns: pageArray(worksheet?.columnRanges ?? [],offset,limit,span =>
      pick(span,['min','max','width','styleIndex','customWidth','bestFit','hidden','outlineLevel','collapsed'])),
    ...(worksheet && !worksheet.opaqueSource ? { counts: {
      merges: worksheet.mergedRanges?.length ?? 0, tables: worksheet.tables?.length ?? 0,
      drawings: worksheet.drawings?.length ?? 0, hyperlinks:worksheet.hyperlinks?.length ?? 0, validations: worksheet.dataValidations?.length ?? 0,
      conditionalFormattingRules: worksheet.conditionalFormattingRules?.length ?? 0,
      protectedRanges:worksheet.protectedRanges?.length??0,
    } } : {}),
    ...pageArray(worksheet?.rows ?? [], offset, limit, row => ({
      id: row.id, row: row.index, hidden: row.hidden, height: row.height, customHeight:row.customHeight,
      ...(row.hidden&&visibility&&{hiddenSources:{
        manual:visibility.manual.has(row.index),filtered:visibility.excluded.has(row.index),
        unknown:visibility.unattributed.has(row.index),outline:!!(row.outlineLevel||row.collapsed),
      }}),
      ...(row.dyDescent !== undefined && {dyDescent:row.dyDescent,declaredCustomHeight:row.declaredCustomHeight}),
      outlineLevel: row.outlineLevel, collapsed:row.collapsed,
    })),
    // Range references can outlast the last materialized row.
    ...(protectedRanges.nextOffset!==undefined && {nextOffset:protectedRanges.nextOffset}),
  };
  if(scope==='objects'&&sheet?.chartDrawings)return {sheet:summary,
    ...pageArray(sheet.chartDrawings,offset,limit,d=>descriptor({kind:'drawing',drawingKind:d.kind,...drawingFields(d)}))};
  if (!worksheet) throw new Error('当前 XLSX 工作表没有可读取的单元格网格');
  if (scope === 'extensions') return { sheet: summary, ...pageArray([...(worksheet.extensions ?? []),...richFilterDetails(worksheet)], offset, limit, descriptor) };
  if (scope === 'objects') return { sheet: summary, ...scanPage(sheetObjects(worksheet,workbook), offset, limit, descriptor) };
  if (scope === 'tables') return {
    sheet: summary, ...pageArray(worksheet.tables ?? [], offset, limit, table => ({
      ...pick(table, ['id', 'name', 'displayName', 'range', 'partPath', 'headerRowCount', 'totalsRowCount','hasAlternativeTextExtension']),
      ...(typeof table.altText==='string'&&{altText:clipped(table.altText,1024),altTextLength:[...table.altText].length}),
      ...(typeof table.altTextSummary==='string'&&{altTextSummary:clipped(table.altTextSummary,1024),altTextSummaryLength:[...table.altTextSummary].length}),
      columnCount: table.columns?.length ?? 0,
    })),
  };

  const reference = boundedText(byCell.has(scope) ? request.cell : request.range, scope, 48).replace(/\$([A-Z]+|\d+)/giu, '$1');
  const range = queryRange(reference);
  if (scope === 'range') return {
    sheet: summary, range: range.reference, sparse: true, sourceState:gridSourceState(part,worksheet,range.start.row),
    ...(worksheet.cells.length>scanBudget || budget!==undefined ? windowPage([sheet],ast,offset,limit,environment,range,undefined,undefined,budget)
      : scanPage(cellsInRange(worksheet,range),offset,limit,cell=>cellView(cell,ast,worksheet,environment))),
  };
  if (reference.includes(':')) throw new TypeError('XLSX cell 必须是单个单元格地址');
  const address = formatXlsxCellReference(range.start);
  const cell = cellAt(worksheet.cells,range.start);
  if(scope==='details') return cellDetails(ast,worksheet,{...range.start,reference:address},cell,offset,limit,environment);
  if (scope === 'syntax') {
    const source = cell?.formula && !hiddenFormula(worksheet,cell) ? formulaText(cell) : undefined;
    if (!cell || source === undefined) return {sheet:summary,address,source:null,items:[],total:0};
    const {syntax,issue} = readXlsxCellFormulaSyntax(cell,source);
    if (!syntax) return {sheet:summary,address,source,diagnostic:issue?.message,
      offset:issue?.offset,endOffset:issue?.endOffset,items:[],total:0};
    const {tokens,expression} = syntax;
    return {sheet:summary,address,source,root:expression.kind,
      ...(offset === 0 ? descriptor({expression}) : {}),
      ...pageArray(tokens,offset,limit,token=>token)};
  }
  if (scope === 'precedents' || scope === 'dependents' || scope === 'impact') {
    // A flat page contains only row-local arithmetic and, optionally, a
    // terminal expression. Build the audit graph from the requested row
    // and each terminal instead of materializing millions of cells.
    let graphSource=ast;
    if(worksheet.pages && [...ast.worksheets.values()].every(s=>s.pages)){
      const worksheets=new Map(ast.worksheets);
      for (const [id,sheet] of ast.worksheets) {
        const pages=sheet.pages;
        if (!pages) continue;
        const subset=id===sheetId ? [...pages.read(range.start.row)] : [];
        if(pages.terminal && !subset.includes(pages.terminal))subset.push(pages.terminal);
        worksheets.set(id,{...sheet,rows:[],cells:subset});
      }
      graphSource={...ast,worksheets};
    }
    const scanned=[...graphSource.worksheets.values()].reduce((n,s)=>n+s.cells.length,0);
    if(budget!==undefined && scanned>budget)throw Object.assign(new RangeError('Dependency graph exceeds the requested scan budget'),
      {code:'XLSX_READ_BUDGET',required:scanned});
    if(cell && hiddenFormula(worksheet,cell) && scope==='precedents')return {sheet:summary,address,restricted:true,items:[],total:0};
    const graph = formulaSnapshot(graphSource,environment);
    const key = sheetId + '!' + address;
    if (scope === 'precedents') return {sheet:summary,address,scanned,
      ...pageArray(graph.dependencyAreas.get(key) ?? [],offset,limit,descriptor)};
    const nodes = scope === 'impact' ? graph.affectedBy([[sheetId,address]]) : graph.dependents(sheetId,address);
    const direct = new Set(graph.dependents(sheetId,address));
    return {sheet:summary,address,scanned,...pageArray(nodes,offset,limit,id=>{
      const at = id.lastIndexOf('!');
      return {sheetId:id.slice(0,at),cell:id.slice(at+1),direct:direct.has(id)};
    })};
  }
  const current=cell ? cellView(cell, ast, worksheet, environment, true) : {
    id: sheetId + ':cell:' + address, reference: address, ...range.start,
    present: false, valueKind: 'blank', value: null,
  };
  const access=cellAccess(ast,worksheet,{...range.start,reference:address});
  const rich = cell?.metadata?.richValue;
  const richValue = cell && rich && !hiddenFormula(worksheet,cell) ? descriptor({
    index:rich.index,structureIndex:rich.structureIndex,type:rich.type,displayText:rich.displayText,
    unknownType:rich.unknownType,fallback:rich.fallback,fieldCount:rich.entries.length,
  }) : undefined;
  return {sheet:summary,cell:{...current,...access,...(branches&&{sourceBranch:branches.selected}),...(richValue && {richValue})}};
}

export function readXlsxAgentView(ast: XlsxReadAst, selector: unknown, environment?: XlsxFormulaEnvironment) {

  if (!ast || ast.kind !== 'xlsx.workbook-ast' || !ast.workbook || !(ast.worksheets instanceof Map)) {
    throw new TypeError('XLSX 工作簿 AST 无效');
  }
  if (!isObject(selector)) throw new TypeError('XLSX 读取范围必须是对象');
  const request = selector;
  const scope = scopes.find(value => value === request.scope);
  if (!scope || Object.keys(request).some(key => !allowedFields.has(key))) {
    throw new TypeError('XLSX 读取范围必须指定有效的 scope 和对应参数');
  }
  return structuredClone({ kind: 'xlsx.ast-selection', xlsx: { scope,
    ...(missingArrayProblem(ast) && {readOnly:true,reason:'missing-array-formula'}),
    ...(ast.source?.signatureParts.length && {readOnly:true,reason:'digital-signatures'}),
    ...readSelection(ast, request, scope, environment) } });
}

// A reference attached to a conversation is a semantic read, independent of
// column width, viewport, hidden rows, or formatting in the desktop renderer.
export function readXlsxAgentSelection(ast: XlsxReadAst, request: Fields, environment?: XlsxFormulaEnvironment) {
  const worksheet = ast.worksheets.get(boundedText(request.sheet, 'sheet', 128));
  if (!worksheet || worksheet.opaqueSource) throw new Error('当前 XLSX 工作表无法读取');
  if (!isList(request.ranges) || !request.ranges.length || request.ranges.length > 64) {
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
