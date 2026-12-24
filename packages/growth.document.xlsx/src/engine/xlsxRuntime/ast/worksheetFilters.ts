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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type {
  XlsxAutoFilterEdit, XlsxAutoFilterModel, XlsxCellPresentation, XlsxFilterCriteria, XlsxRichValueModel,
  XlsxWorksheetModel,
} from '../spreadsheet/spreadsheetTypes.js';
import type { CalculationCell, CalculationSheet, StringTable } from '../spreadsheet/calculationTypes.js';
import type { XlsxDateSystem } from '../spreadsheet/dateSerial.js';
import { isList } from '../spreadsheet/array.js';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { parseXlsxCellRangeReference } from '../spreadsheet/cellReference.js';
import { compileRichFilter } from '../spreadsheet/richFilterSort.js';
import { parseXlsxAutoFilter } from '../spreadsheet/filter.js';
import { childOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import { convertDynamicFilter } from '../spreadsheet/conformanceLexicals.js';
import { buildXlsxAutoFilterElement } from '../spreadsheet/filterEditor.js';
import { wildcardExpression } from '../spreadsheet/formulaCalculation.js';
import { xlsxWorksheetFilterKey } from '../spreadsheet/rowVisibilitySource.js';
import { xlsxCellDisplayPresentation } from '../spreadsheet/worksheetModel.js';
import { conditionalMatches } from './conditionalView.js';
import { filterIconReader } from './filterRefresh.js';
import { xlsxIsoDateSerial, xlsxSerialToDateTime } from '../spreadsheet/dateSerial.js';

const namespace = OOXML_NAMESPACE.spreadsheetml;
const MAX_FILTER_ROWS = 1_000_000;
const missingCache = Symbol('missing-cache');
const comparison = new Intl.Collator('und', { sensitivity: 'accent' });

type Criteria = Exclude<XlsxFilterCriteria, {kind:'rich'}>;
type Dynamic = Extract<Criteria,{kind:'dynamic'}>;
type Color = {kind?:string; rgb?:string; sourceRgb?:string};
type FilterStyle = {
  fill?: {kind?:string; pattern?:string; foreground?:Color; background?:Color};
  font?: {color?:Color};
  numberFormat?: {code?: string};
};
type Styles = readonly (FilterStyle|undefined)[] | undefined;
type CriteriaScope = {reference?:string; columns:readonly {columnId:number; criteria?:XlsxFilterCriteria}[]};
type FilterSheet = Pick<CalculationSheet,'cells'|'rows'|'autoFilter'|'tables'> & {
  filterVisibility?: FilterVisibility;
  conditionalFormattingRules?: readonly import('../spreadsheet/cellPresentation.js').Rule[];
  cellPresentations: ReadonlyMap<string,{temporal?:XlsxCellPresentation['temporal']; resolvedStyle?:FilterStyle}>;
};
type ConditionReader = Parameters<typeof conditionalMatches>[0];
type FilterReader = ConditionReader & {
  metadataCatalog?: {richValues?:{values:readonly XlsxRichValueModel[]}};
};
type Calendar = Partial<Record<'year'|'month'|'day'|'hour'|'minute'|'second',number>>;
type FilterValue = Exclude<ReturnType<typeof filterValue>, typeof missingCache>;
type Test = (value: FilterValue, date?: Calendar) => boolean | undefined;
type VisibilitySheet = {
  rows:readonly {index:number;hidden?:boolean}[];
  filterVisibility?:FilterVisibility;
  opaqueSource?:boolean;
  autoFilter?:XlsxAutoFilterModel;
  tables?:XlsxWorksheetModel['tables'];
};
type VisibilityView = {worksheets: ReadonlyMap<string,VisibilitySheet>};
export type ColumnFilterInput = {reference?:string; columnId:number; criteria:XlsxFilterCriteria|null};

function dateBounds(criteria: Dynamic,system: XlsxDateSystem) {
  // P4 §15.4.2.1. Evaluate each endpoint independently. A transitional
  // document can supply only one ISO endpoint alongside its numeric pair.
  const from=criteria.valueIso===undefined?criteria.value:xlsxIsoDateSerial(criteria.valueIso,system);
  const until=criteria.maximumValueIso===undefined?criteria.maximumValue:xlsxIsoDateSerial(criteria.maximumValueIso,system);
  return {from,until};
}

export function normalizeXlsxAutoFilter(filter: XlsxAutoFilterEdit|null, sheetId: string, dateSystem: XlsxDateSystem, strict: boolean) {
  if (filter===null) return {replacement:null};
  if (!filter || typeof filter!=='object') throw new TypeError('XLSX autoFilter edit must be an object or null');
  const element=buildXlsxAutoFilterElement('',namespace,filter);
  if(strict)for(const column of childOoxmlElements(element,namespace,'filterColumn')){
    for(const item of childOoxmlElements(column,namespace,'dynamicFilter'))convertDynamicFilter(item,dateSystem);
  }
  const replacement=parseXlsxAutoFilter(element,namespace,sheetId+':auto-filter');
  if (!replacement?.reference) throw new Error('Missing XLSX auto-filter range');
  for(const {criteria} of replacement.columns){
    if(criteria?.kind!=='dynamic')continue;
    const {from,until}=dateBounds(criteria,dateSystem);
    if(criteria.type.endsWith('Average')){
      if(criteria.value===undefined||criteria.valueIso!==undefined||until!==undefined)
        throw new Error('dynamicFilter '+criteria.type+' requires a numeric val only');
    }else if(criteria.type==='null'||/^[QM]\d+$/u.test(criteria.type)){
      if(from!==undefined||until!==undefined)throw new Error('dynamicFilter '+criteria.type+' does not have date bounds');
    }else if(from===undefined||until===undefined||from>=until){
      throw new Error('dynamicFilter requires an increasing date interval');
    }
  }
  const range=parseXlsxCellRangeReference(replacement.reference);
  if (range.end.row-range.start.row>MAX_FILTER_ROWS && replacement.columns.some(c=>c.criteria))
    throw new RangeError('XLSX filter range exceeds '+MAX_FILTER_ROWS+' data rows');
  return {replacement,reference:range.reference};
}

export function normalizeXlsxFilterColumn(command: ColumnFilterInput, worksheet: Pick<XlsxWorksheetModel,'id'|'autoFilter'>) {
  const source = command.reference ?? worksheet.autoFilter?.reference;
  if (!source) throw new TypeError('XLSX filter column requires a range reference');
  const range = parseXlsxCellRangeReference(source);
  const width = range.end.column - range.start.column + 1;
  if (!Number.isSafeInteger(command.columnId) || command.columnId < 0 || command.columnId >= width) {
    throw new RangeError(`XLSX filter column is outside 0:${width - 1}`);
  }
  if (range.end.row - range.start.row > MAX_FILTER_ROWS) {
    throw new RangeError(`XLSX filter range exceeds ${MAX_FILTER_ROWS} data rows`);
  }
  if (command.criteria === null) return { reference: range.reference, columnId: command.columnId, criteria: null };
  if (!['values', 'custom', 'color', 'dynamic', 'top10'].includes(command.criteria?.kind)) {
    throw new TypeError('XLSX filter column requires values, a custom comparison, color, rank or dynamic criteria');
  }
  if(command.criteria.kind==='top10'){
    const {value,percent}=command.criteria;
    if(!Number.isSafeInteger(value)||value<1||value>(percent?100:500))
      throw new RangeError('请指定 1 到 500 项或 1 到 100 的百分比。');
  }
  const criteria = command.criteria.kind === 'values'
    ? { ...command.criteria, dateGroups: command.criteria.dateGroups ?? [], values: command.criteria.values ?? [] } : command.criteria;
  const filter = buildXlsxAutoFilterElement('', namespace, {
    reference: range.reference, columns: [{ columnId: command.columnId, criteria }],
  });
  const normalized = parseXlsxAutoFilter(filter, namespace, `${worksheet.id}:auto-filter`)?.columns[0]?.criteria;
  if (!normalized) throw new TypeError('XLSX filter column requires valid criteria');
  return { reference: range.reference, columnId: command.columnId, criteria: normalized };
}

export function updateXlsxFilterColumn(previous: XlsxAutoFilterModel|undefined, edit: ReturnType<typeof normalizeXlsxFilterColumn>, sheetId: string): XlsxAutoFilterModel|undefined {
  const sameRange = previous?.reference === edit.reference;
  const columns = sameRange ? [...previous.columns] : [];
  const at = columns.findIndex(column => column.columnId === edit.columnId);
  const prior = columns[at];
  if (!edit.criteria) {
    if (!prior?.criteria) return previous;
    if (prior.hiddenButton || !prior.showButton) {
      const { criteria, ...column } = prior;
      columns[at] = Object.freeze(column);
    } else columns.splice(at, 1);
  } else {
    const column = prior ?? {
      index:columns.length,
      id: `${sheetId}:auto-filter:column:${edit.columnId}`, columnId: edit.columnId, hiddenButton: false, showButton: true,
    };
    if (JSON.stringify(prior?.criteria) === JSON.stringify(edit.criteria)) return previous;
    const replacement = Object.freeze({ ...column, criteria: edit.criteria });
    if (!prior) {
      const following = columns.findIndex(item => item.columnId > edit.columnId);
      columns.splice(following < 0 ? columns.length : following, 0, replacement);
    } else columns[at] = replacement;
  }
  return Object.freeze({
    ...(sameRange ? previous : { id: `${sheetId}:auto-filter`, reference: edit.reference }),
    columns: Object.freeze(columns.map((column, index) => Object.freeze({ ...column, index }))),
  });
}

type FilterVisibility={manual:ReadonlySet<number>; excluded:ReadonlySet<number>; unattributed:ReadonlySet<number>};
type FilterExtent = {reference?:string;columns?:readonly {criteria?:object}[]};
export function xlsxFilterVisibility(worksheet: {
    filterVisibility?:FilterVisibility; rows?:readonly {index:number; hidden?:boolean}[];
    autoFilter?:FilterExtent; tables?:readonly {filter?:FilterExtent}[];
}) {
  if (worksheet.filterVisibility) return worksheet.filterVisibility;
  const manual = new Set<number>();
  const excluded = new Set<number>();
  const unattributed = new Set<number>();
  const workbookFilter = worksheet.autoFilter?.columns?.some(column => column.criteria) ? [worksheet.autoFilter.reference] : [];
  const tableFilters = (worksheet.tables ?? []).flatMap(table=>table.filter?.columns?.some(column=>column.criteria) ? [table.filter.reference] : []);
  const active = [...workbookFilter, ...tableFilters];
  const possibleFilters = active.filter(value=>value!==undefined).map(parseXlsxCellRangeReference);
  for (const row of worksheet.rows ?? []) {
    if (!row.hidden) continue;
    // SpreadsheetML stores one effective flag. An active filter can overlap a manual hide.
    if (active.includes(undefined) || possibleFilters.some(area => row.index > area.start.row && row.index <= area.end.row)) unattributed.add(row.index);
    else manual.add(row.index);
  }
  return Object.freeze({ manual, excluded, unattributed });
}

// SUBTOTAL uses the effect of current criteria even where an imported flag has no known origin.
export function xlsxFilterEffectRows(worksheet: FilterSheet, sharedStrings: StringTable, styles: Styles, dateSystem: XlsxDateSystem) {
  const { excluded, unattributed } = xlsxFilterVisibility(worksheet);
  if (!unattributed.size) return excluded;
  const filters = prepareWorksheetFilters(worksheet,worksheet.autoFilter,sharedStrings,styles,dateSystem);
  // Imported rows use a single hidden flag. Include a hidden row which
  // satisfies every active filter. If a criterion cannot be evaluated,
  // preserve the imported exclusion instead of guessing that the row passed.
  const unknownRange=[worksheet.autoFilter,...(worksheet.tables ?? []).map((table)=>table.filter)]
    .some(filter=>filter && !filter.reference && filter.columns.some((column)=>column.criteria));
  if (unknownRange) return new Set([...excluded,...unattributed]);
  return filters.length ? new Set([...excluded,...[...unattributed].filter(row=>filters.some(filter=>filter.matches(row)!==true))]) : excluded;
}

// A table slicer may return from another editor with filter criteria and
// effective row flags but no rowVisibility extension or sheetPr.filterMode.
// Attribute only rows the old table criteria demonstrably excluded. Evaluate
// the old table before replacing its column, never the incoming selection.
export function previousTableFilterVisibility(sheet: XlsxWorksheetModel & {filterVisibility?:FilterVisibility},table: XlsxWorksheetModel['tables'][number]|undefined,sharedStrings: StringTable,styles: Styles,dateSystem: XlsxDateSystem,reapply=false,touched: Set<number> | undefined,ast: FilterReader & {workbook:{advancedData?:import('../spreadsheet/advancedData.js').PivotCatalog}}) {
  const previous=xlsxFilterVisibility(sheet);
  const previousFilter=table?.filter??(reapply?sheet.autoFilter:undefined);
  if(!previous.unattributed.size||!previousFilter?.reference)return previous;
  const active=prepareFilter(sheet,previousFilter,sharedStrings,styles,dateSystem,ast?.metadataCatalog?.richValues?.values,ast);
  if(!active)return previous;
  const manual=new Set(previous.manual),excluded=new Set(previous.excluded),unattributed=new Set(previous.unattributed);
  const others=[sheet.autoFilter,...sheet.tables.map((t)=>t.filter)].filter(filter=>filter!==previousFilter)
    .filter(filter=>filter?.columns.some((column)=>column.criteria));
  const slicerOwned=table&&previousFilter.columns.filter((c)=>c.criteria).every((c)=>
    ast?.workbook.advancedData?.pivotLinks?.slicers?.some((link)=>link.kind==='table'&&link.tableId===table.numericId&&
      link.tableColumn===table.columns[c.columnId]?.id&&link.views.some((view)=>view.sheetPart===sheet.partPath)));
  const otherTests=others.map(filter=>prepareFilter(sheet,filter,sharedStrings,styles,dateSystem,ast?.metadataCatalog?.richValues?.values,ast));
  for(const row of sheet.rows){
    if((touched&&!touched.has(row.index))||!unattributed.has(row.index)||row.index<active.start||row.index>active.end||
      row.height===0||row.collapsed||row.outlineLevel>0)continue;
    const matches=active.matches(row.index);
    if(matches===false){
      excluded.add(row.index);
      // A failed predicate proves exclusion, but the same imported hidden
      // bit may also represent a manual hide. Keep that uncertainty until
      // the editor resolves it. A linked table slicer owns its own mask.
      if(slicerOwned)unattributed.delete(row.index);
    }else if(matches===true&&!previous.excluded.has(row.index)&&
      otherTests.every(test=>test?.matches(row.index)===true)){
      manual.add(row.index);
      unattributed.delete(row.index);
    }
  }
  return Object.freeze({manual,excluded,unattributed});
}

// Clearing criteria is not permission to unhide an imported row. Record
// a user's explicit decision only for the rows covered by this filter.
export function resolveImportedFilterRows(sheet: Pick<XlsxWorksheetModel,'rows'>,filter: CriteriaScope,previous: FilterVisibility,resolution: {manual:readonly number[];filtered:readonly number[]}){
  if(!resolution||!filter?.reference||!isList(resolution.manual)||!isList(resolution.filtered))
    throw new TypeError('请选择要保留隐藏的行。');
  const {start,end}=parseXlsxCellRangeReference(filter.reference);
  const seen=new Set<number>(),manual=new Set(previous.manual),unattributed=new Set(previous.unattributed);
  const rows=new Map(sheet.rows.filter((r)=>r.hidden).map((r)=>[r.index,r]));
  for(const group of ['manual','filtered'] as const)for(const index of resolution[group]){
    const row=rows.get(index);
    if(!Number.isSafeInteger(index)||seen.has(index)||!row||index<=start.row||index>end.row||
        (!unattributed.has(index)&&!manual.has(index)))throw new Error('隐藏行已变化，请重新检查。');
    seen.add(index);
    // A row also covered by an outline, zero height or a proven manual
    // hide stays hidden. Resolve only the ambiguous filter contribution.
    if(row.height===0||row.collapsed||row.outlineLevel>0||manual.has(index))continue;
    if(group==='manual')manual.add(index);
    else if(!previous.excluded.has(index))throw new Error('无法确认该行由筛选隐藏，请单独取消隐藏。');
    unattributed.delete(index);
  }
  return Object.freeze({manual,excluded:previous.excluded,unattributed});
}

export function nextXlsxFilterVisibility(worksheet: FilterSheet, autoFilter: CriteriaScope|undefined, sharedStrings: StringTable, styles: Styles, dateSystem: XlsxDateSystem, richValues: readonly XlsxRichValueModel[]|undefined, ast: FilterReader) {
  const previous = xlsxFilterVisibility(worksheet);
  const filters = prepareWorksheetFilters(worksheet,autoFilter,sharedStrings,styles,dateSystem,richValues,ast);
  const excluded = new Set<number>();
  for (const filter of filters) {
    for (let row = filter.start; row <= filter.end; row++) {
      const matches = filter.matches(row);
      if (matches === false || matches === undefined && previous.excluded.has(row)) excluded.add(row);
    }
  }
  return Object.freeze({ manual: previous.manual, excluded, unattributed: previous.unattributed });
}

function prepareWorksheetFilters(worksheet: FilterSheet,autoFilter: CriteriaScope|undefined,sharedStrings: StringTable,styles: Styles,dateSystem: XlsxDateSystem,richValues?: readonly XlsxRichValueModel[],ast?: FilterReader) {
  return [autoFilter,...(worksheet.tables ?? []).map((table)=>table.filter)]
    .flatMap(filter=>prepareFilter(worksheet,filter,sharedStrings,styles,dateSystem,richValues,ast) ?? []);
}

export function editXlsxManualRowVisibility(worksheet: FilterSheet, command: {row:number;hidden?:boolean|null}, visibility: FilterVisibility, sharedStrings: StringTable, styles: Styles, dateSystem: XlsxDateSystem) {
  const manual = new Set(visibility.manual);
  const excluded = new Set(visibility.excluded);
  const unattributed = new Set(visibility.unattributed);
  if (command.hidden === true) manual.add(command.row);
  else manual.delete(command.row);
  unattributed.delete(command.row);
  if (prepareWorksheetFilters(worksheet,worksheet.autoFilter,sharedStrings,styles,dateSystem)
      .some(filter=>filter.matches(command.row)===false)) excluded.add(command.row);
  const changed = manual.has(command.row) !== visibility.manual.has(command.row)
    || excluded.has(command.row) !== visibility.excluded.has(command.row)
    || unattributed.has(command.row) !== visibility.unattributed.has(command.row);
  return { visibility: Object.freeze({ manual, excluded, unattributed }), changed };
}

export function retainXlsxFilterVisibility<T extends VisibilityView>(previous: VisibilityView, parsed: T) {
  let worksheets: Map<string,VisibilitySheet>|undefined;
  for (const [id, worksheet] of previous.worksheets) {
    if (!worksheet.filterVisibility) continue;
    const restored = parsed.worksheets.get(id);
    if (!restored || restored.opaqueSource || restored.filterVisibility
      || xlsxWorksheetFilterKey(worksheet.autoFilter,worksheet.tables)!==xlsxWorksheetFilterKey(restored.autoFilter,restored.tables)) continue;
    const before = worksheet.rows.filter((row)=> row.hidden).map((row)=> row.index);
    const after = restored.rows.filter((row)=> row.hidden).map((row)=> row.index);
    if (before.length !== after.length || before.some((row,index) => row !== after[index])) continue;
    worksheets ??= new Map(parsed.worksheets);
    worksheets.set(id, Object.freeze({ ...restored, filterVisibility: worksheet.filterVisibility }));
  }
  return worksheets ? Object.freeze({ ...parsed, worksheets }) : parsed;
}

function prepareFilter(worksheet: FilterSheet, autoFilter: CriteriaScope|undefined, sharedStrings: StringTable, styles: Styles, dateSystem: XlsxDateSystem, richValues?: readonly XlsxRichValueModel[], ast?: FilterReader) {
  if (!autoFilter?.reference) return;
  const range = parseXlsxCellRangeReference(autoFilter.reference);
  const start = range.start.row + 1;
  const end = range.end.row;
  const icon=autoFilter.columns.some(c=>c.criteria?.kind==='icon')?filterIconReader(worksheet,dateSystem,ast):undefined;
  // Keep rich values separate from ordinary scalar caches. An absent rich
  // value has a different meaning from a blank text cell.
  const columns = new Map<number,{ test:(row:number)=>boolean|undefined; insert:(cell:CalculationCell)=>void }>();
  for (const {columnId,criteria} of autoFilter.columns) {
    if (!criteria) continue;
    const index = range.start.column + columnId;
    if (criteria.kind==='rich') {
      const records = new Map<number,XlsxRichValueModel>();
      const matches=compileRichFilter(criteria,richValues,
        rule=>{
          if (!rule.operator || typeof rule.value!=='string') return ()=>undefined;
          return compileCriteria({kind:'custom',and:false,conditions:[{operator:rule.operator,value:rule.value}]},styles);
        },
        rule=>{
          const {year,grouping}=rule;
          if (year===undefined || !grouping) return ()=>undefined;
          const compare=compileCriteria({kind:'values',blank:false,values:[],dateGroups:[{...rule,year,grouping}]},styles);
          return serial=>{
            if(typeof serial!=='number')return;
            try{return compare('',xlsxSerialToDateTime(serial,dateSystem))}
            catch{return}
          };
        });
      columns.set(index,{
        test:row=>matches(records.get(row)),
        insert(cell){if(cell.metadata?.richValue) records.set(cell.row,cell.metadata.richValue)},
      });
      continue;
    }
    const matches=compileCriteria(criteria,styles,dateSystem);
    const cells = new Map<number,{value:FilterValue|typeof missingCache;date?:Calendar}>();
    columns.set(index,{
      test(row){
        const {value='',date} = cells.get(row) ?? {};
        return value===missingCache ? undefined : matches(value,date);
      },
      insert(cell){
        const value = criteria.kind==='icon'?iconValue(icon?.(cell)):
          ['dynamic','top10','custom'].includes(criteria.kind)&&cell.content?.kind==='date'?xlsxIsoDateSerial(cell.content.iso,dateSystem):
          criteria.kind==='color' ? xlsxCellFilterRgb(worksheet,cell,criteria.cellColor,ast) : filterValue(cell,sharedStrings);
        const date = criteria.kind==='values' && criteria.dateGroups.length || criteria.kind==='dynamic'
          ? filterCalendar(worksheet,cell,dateSystem,true) : undefined;
        cells.set(cell.row,{value,...optionalField('date', date)});
      }
    });
  }
  if (!columns.size) return;
  for (const cell of worksheet.cells) {
    if (cell.row >= start && cell.row <= end) columns.get(cell.column)?.insert(cell);
  }
  return {
    start, end,
    matches(row: number) {
      if (row < start || row > end) return true;
      let uncertain = false;
      for (const column of columns.values()) {
        const result = column.test(row);
        if (result === false) return false;
        if (result === undefined) uncertain = true;
      }
      return uncertain ? undefined : true;
    },
  };
}

function iconValue(value: string | undefined | null) {
  return value===undefined?missingCache:value??'';
}

function filterValue(cell: CalculationCell, sharedStrings: StringTable) {
  const content = cell.content;
  if (!content) return cell.formula ? missingCache : '';
  if (content.kind === 'inlineString') return 'text' in content.value ? content.value.text : undefined;
  if (content.kind === 'blank') return '';
  if (content.kind === 'sharedString') return sharedStrings[content.index]?.text ?? missingCache;
  if (content.kind === 'date') return content.iso;
  if (content.kind === 'error') return content.code;
  return content.value ?? '';
}

function filterCalendar(worksheet: FilterSheet,cell: CalculationCell,dateSystem: XlsxDateSystem,explicit=false,format?: string):Calendar|undefined {
  const {content} = cell;
  if (content?.kind==='date') {
    const iso = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d))?/u.exec(content.iso);
    if (iso) return {year:Number(iso[1]),month:Number(iso[2]),day:Number(iso[3]),
      hour:Number(iso[4] ?? 0),minute:Number(iso[5] ?? 0),second:Number(iso[6] ?? 0)};
  }
  if (content?.kind!=='number') return;
  const presentation = worksheet.cellPresentations.get(cell.reference);
  const previous = presentation?.temporal;
  const temporal = format===undefined && previous && 'serial' in previous && previous.serial===content.value ? previous
    : xlsxCellDisplayPresentation(content,format ?? presentation?.resolvedStyle?.numberFormat?.code ?? 'General',dateSystem).temporal;
  if ((temporal?.kind==='calendar' || temporal?.kind==='excel1900LeapDay') && 'year' in temporal.value) return temporal.value;
  if (explicit && !temporal) {
    try { return xlsxSerialToDateTime(content.value,dateSystem ?? '1900') }
    catch { return }
  }
  return undefined;
}

export function xlsxFilterChoices(worksheet: FilterSheet, columnId: number, sharedStrings: StringTable, styles: Styles, display: (row:number,column:number)=>{value?:string|number|boolean;style?:{numberFormat?:string}}|undefined, dateSystem: XlsxDateSystem, tableId: string, ast: FilterReader) {
  const filter = tableId ? worksheet?.tables?.find((table)=>table.id===tableId)?.filter : worksheet?.autoFilter;
  if (!filter?.reference) return { choices: [] };
  const range = parseXlsxCellRangeReference(filter.reference);
  if (!Number.isSafeInteger(columnId) || columnId < 0 || columnId > range.end.column-range.start.column) {
    throw new RangeError('Invalid worksheet filter column');
  }
  const column = range.start.column + columnId;
  const active = filter.columns.find((item) => item.columnId === columnId);
  const valuesFilter = active?.criteria?.kind === 'values' ? active.criteria : undefined;
  const otherColumns = filter.columns.filter((item) => item.columnId !== columnId);
  const other = prepareFilter(worksheet,{ ...filter,columns:otherColumns },sharedStrings,styles,dateSystem,ast?.metadataCatalog?.richValues?.values,ast);
  const selected = active?.criteria && prepareFilter(worksheet,{ ...filter,columns:[active] },sharedStrings,styles,dateSystem,ast?.metadataCatalog?.richValues?.values,ast);
  let blanks = range.end.row-range.start.row;
  if (other) {
    blanks = 0;
    for (let row=other.start;row<=other.end;row++) if (other.matches(row) !== false) blanks++;
  }
  const choices = new Map<string,{key:string; label:string; count:number; selected:boolean; date?:Calendar}>();
  const colors = {fill:new Set<string>(),font:new Set<string>()};
  let numbers=0,texts=0;
  const monthGroups = new Map<string,{key:string; year?:number; month?:number; count:number; selected:boolean}>();
  const monthKey = (date: {year?:number;month?:number}) => String(date.year).padStart(4,'0')+'-'+String(date.month).padStart(2,'0');
  for (const cell of worksheet.cells) {
    if (cell.column !== column || cell.row <= range.start.row || cell.row > range.end.row || other?.matches(cell.row) === false) continue;
    for (const source of ['fill','font'] as const) {
      const rgb=xlsxCellFilterRgb(worksheet,cell,source==='fill',ast);
      if(rgb&&/^[0-9A-F]{6}$/u.test(rgb))colors[source].add('#'+rgb);
    }
    const value = filterValue(cell,sharedStrings);
    if (value === '') continue;
    blanks--;
    if (value === missingCache) continue;
    if(typeof value==='number')numbers++;else texts++;
    const key = String(value);
    const folded = key.toLocaleLowerCase('und');
    const entry = choices.get(folded);
    const checked = selected?.matches(cell.row) !== false;
    const projected = display(cell.row,column);
    const date = filterCalendar(worksheet,cell,dateSystem,Boolean(valuesFilter?.dateGroups?.length),projected?.style?.numberFormat);
    if (date) {
      const key = monthKey(date);
      const month = monthGroups.get(key);
      if (month) { month.count++; month.selected ||= checked }
      else monthGroups.set(key,{key,...optionalField('year', date.year),...optionalField('month', date.month),count:1,selected:checked});
    }
    if (entry) { entry.count++; entry.selected ||= checked }
    else choices.set(folded,{ key,label:String(projected?.value ?? '') || key,count:1,selected:checked,
      ...(date?{date:omitUndefined({year:date.year,month:date.month,day:date.day})}:{}) });
  }
  if (active?.criteria?.kind === 'values') for (const key of active.criteria.values) {
    if (key===undefined) continue;
    const folded = key.toLocaleLowerCase('und');
    if (key && !choices.has(folded)) choices.set(folded,{ key,label:key,count:0,selected:true });
  }
  for (const group of valuesFilter?.dateGroups ?? []) {
    if (group.grouping!=='month') continue;
    const key = monthKey(group);
    if (!monthGroups.has(key)) monthGroups.set(key,{key,year:group.year,...optionalField('month', group.month),count:0,selected:true});
  }
  const result = [...choices.values()].sort((a,b) => comparison.compare(a.label,b.label));
  if (blanks > 0 || valuesFilter?.blank === true) result.push({
    key:'',label:'',count:blanks,selected:!selected || active.criteria.kind === 'values' && active.criteria.blank === true,
  });
  const title=worksheet.cells.find(c=>c.row===range.start.row&&c.column===column);
  const rawTitle=title&&filterValue(title,sharedStrings);
  const header=String(display(range.start.row,column)?.value??(rawTitle===missingCache?'':rawTitle??''));
  return {choices:result,header,dateSystem,colors:{fill:[...colors.fill],font:[...colors.font]},
    columnType:monthGroups.size?'date':numbers>texts?'number':'text',months:[...monthGroups.values()].sort((left,right)=>left.key.localeCompare(right.key)) };
}

// Resolve each property separately. A higher-priority font rule does
// not suppress a fill from a lower-priority rule unless it stops evaluation.
export function xlsxCellFilterRgb(sheet: FilterSheet,cell: CalculationCell | undefined,fill: boolean,ast: Parameters<typeof conditionalMatches>[0] | undefined) {
  if(cell&&ast&&sheet.conditionalFormattingRules?.length){
    const value=filterValue(cell,ast.sharedStrings??[]);
    if(value!==missingCache){
      for(const rule of conditionalMatches(ast,sheet,cell,value)){
        const rgb=xlsxFilterRgb(rule.differentialStyle,fill);
        if(rgb)return rgb;
      }
    }
  }
  return xlsxFilterRgb(cell ? sheet.cellPresentations?.get(cell.reference)?.resolvedStyle : undefined,fill)??(fill?'FFFFFF':'000000');
}

// Choices in the sort dialog come from the same conditional formats as
// the sheet and the filter picker, even when no AutoFilter is installed.
export function xlsxSortPalette(worksheet: FilterSheet, ast: ConditionReader & {workbook:{properties:{dateSystem:XlsxDateSystem}}}, reference: string, column: number, hasHeader: boolean) {
  const {start,end}=parseXlsxCellRangeReference(reference);
  if(!Number.isSafeInteger(column)||column<start.column||column>end.column)throw new RangeError('排序列超出所选区域。');
  const colors={fill:new Set<string>(),font:new Set<string>()},icons=new Set<string>();
  const icon=filterIconReader(worksheet,ast.workbook.properties.dateSystem,ast);
  const first=start.row+Number(hasHeader);
  let count=0;
  for(const cell of worksheet.cells) {
    if(cell.column!==column||cell.row<first||cell.row>end.row)continue;
    count++;
    for(const key of ['fill','font'] as const){
      const rgb=xlsxCellFilterRgb(worksheet,cell,key==='fill',ast);
      if(rgb)colors[key].add('#'+rgb);
    }
    const mark=icon(cell);
    if(mark)icons.add(mark);
  }
  if(count<end.row-first+1){
    colors.fill.add('#FFFFFF');
    colors.font.add('#000000');
  }
  return {fill:[...colors.fill],font:[...colors.font],icons:[...icons]};
}

export function xlsxFilterRgb(style: FilterStyle | undefined, cellColor: boolean) {
  const fill = style?.fill;
  const color = cellColor
    ? (fill?.pattern === 'solid' ? fill.foreground ?? fill.background : fill?.background)
    : style?.font?.color;
  return (color?.rgb ?? color?.sourceRgb)?.slice(-6).toUpperCase();
}

function compileCriteria(criteria: Criteria,styles: Styles,dateSystem:XlsxDateSystem='1900'): Test {
  if(criteria.kind==='icon'){
    if(criteria.iconSet==='NoIcons')return ()=>true;
    if(criteria.iconId===undefined)return (value)=>value==='';
    const key=criteria.iconSet+':'+criteria.iconId;
    return (value)=>value===key;
  }
  if(criteria.kind==='top10'){
    return (value)=>typeof value!=='number'?false:criteria.filterValue===undefined?undefined:
      criteria.top?value>=criteria.filterValue:value<=criteria.filterValue;
  }
  if(criteria.kind==='dynamic'){
    const {type}=criteria;
    if(type==='null')return ()=>true;
    if(/^M\d+$/u.test(type))return (_,date)=>date?.month===Number(type.slice(1));
    if(/^Q\d$/u.test(type))return (_,date)=>date?.month!==undefined&&Math.ceil(date.month/3)===Number(type.slice(1));
    const {from,until}=dateBounds(criteria,dateSystem);
    return (value)=>{
      if(typeof value!=='number')return false;
      if(from===undefined)return;
      if(type==='aboveAverage')return value>from;
      if(type==='belowAverage')return value<from;
      if(until!==undefined)return value>=from&&value<until;
      return undefined;
    };
  }
  // P1 permits an absent val. Never silently turn it into the empty string
  // or unhide rows whose previous filter result cannot be inferred.
  if ('missingValues' in criteria && criteria.missingValues) return () => undefined;
  if (criteria.kind === 'color') {
    const color = xlsxFilterRgb(criteria.differentialFormatId===undefined?undefined:styles?.[criteria.differentialFormatId],criteria.cellColor);
    return (value)=> color === undefined ? undefined : value === color;
  }
  if (criteria.kind === 'values') {
    const values = new Set(criteria.values.map((value)=> value?.toLocaleLowerCase('und')));
    const parts = ['year','month','day','hour','minute','second'] as const;
    const groups = criteria.dateGroups.map((group)=>parts.slice(0,parts.indexOf(group.grouping)+1).map(part=>[part,group[part]] as const));
    const gregorian = !criteria.calendarType || ['none','gregorian'].includes(criteria.calendarType);
    return (value,date) => {
      if (value === '' && criteria.blank === true) return true;
      if (values.has(String(value).toLocaleLowerCase('und'))) return true;
      if (groups.length && !gregorian) return undefined;
      return Boolean(date && groups.some((group)=>group.length && group.every(([part,value])=>date[part]===value)));
    };
  }
  if (criteria.kind !== 'custom') return () => undefined;
  const conditions = criteria.conditions.map(({ operator, value = '' }) => {
    const equality = operator === 'equal' || operator === 'notEqual';
    const wildcard = equality && /[*?~]/u.test(value) ? wildcardExpression(value) : undefined;
    const number = value.trim().length ? Number(value) : NaN;
    return (candidate:FilterValue) => {
      if (wildcard) return operator === 'equal' ? wildcard(String(candidate)) : !wildcard(String(candidate));
      if (Number.isFinite(number) && typeof candidate !== 'number') return false;
      const relative = Number.isFinite(number) && typeof candidate==='number' ? candidate - number : comparison.compare(String(candidate), value);
      switch (operator) {
        case 'equal': return relative === 0;
        case 'notEqual': return relative !== 0;
        case 'greaterThan': return relative > 0;
        case 'greaterThanOrEqual': return relative >= 0;
        case 'lessThan': return relative < 0;
        case 'lessThanOrEqual': return relative <= 0;
      }
      return undefined;
    };
  });
  return (value) => criteria.and ? conditions.every((matches) => matches(value)) : conditions.some((matches) => matches(value));
}
