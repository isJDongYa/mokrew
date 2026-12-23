import type {
  SpreadsheetEdit, SpreadsheetReadView, SpreadsheetSnapshot, XlsxAutoFilterEdit, XlsxWorksheetCellModel,
  XlsxWorksheetModel,
} from '../spreadsheet/spreadsheetTypes.js';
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

function dateBounds(criteria: Record<string, any>,system: string) {
  // P4 §15.4.2.1. Evaluate each endpoint independently. A transitional
  // document can supply only one ISO endpoint alongside its numeric pair.
  const from=criteria.valueIso===undefined?criteria.value:xlsxIsoDateSerial(criteria.valueIso,system);
  const until=criteria.maximumValueIso===undefined?criteria.maximumValue:xlsxIsoDateSerial(criteria.maximumValueIso,system);
  return {from,until};
}

export function normalizeXlsxAutoFilter(filter: XlsxAutoFilterEdit, sheetId: string, dateSystem: '1900' | '1904' | 'strict1900', strict: boolean) {
  if (filter===null) return {replacement:null};
  if (!filter || typeof filter!=='object') throw new TypeError('XLSX autoFilter edit must be an object or null');
  const element=buildXlsxAutoFilterElement('',namespace,filter);
  if(strict)for(const column of childOoxmlElements(element,namespace,'filterColumn')){
    for(const item of childOoxmlElements(column,namespace,'dynamicFilter'))convertDynamicFilter(item,dateSystem);
  }
  const replacement=parseXlsxAutoFilter(element,namespace,sheetId+':auto-filter')!;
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
  const range=parseXlsxCellRangeReference(replacement.reference!);
  if (range.end.row-range.start.row>MAX_FILTER_ROWS && replacement.columns.some(c=>c.criteria))
    throw new RangeError('XLSX filter range exceeds '+MAX_FILTER_ROWS+' data rows');
  return {replacement,reference:range.reference};
}

export function normalizeXlsxFilterColumn(command: SpreadsheetEdit, worksheet: Record<string, any>) {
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
  return { reference: range.reference, columnId: command.columnId,
    criteria: parseXlsxAutoFilter(filter, namespace, `${worksheet.id}:auto-filter`)!.columns[0]!.criteria };
}

export function updateXlsxFilterColumn(previous: Record<string, any>, edit: SpreadsheetEdit, sheetId: string) {
  const sameRange = previous?.reference === edit.reference;
  const columns = sameRange ? [...previous.columns] : [];
  const at = columns.findIndex(column => column.columnId === edit.columnId);
  if (!edit.criteria) {
    if (at < 0) return previous;
    if (!columns[at].criteria) return previous;
    if (columns[at].hiddenButton || !columns[at].showButton) {
      const { criteria, ...column } = columns[at];
      columns[at] = Object.freeze(column);
    } else columns.splice(at, 1);
  } else {
    const column = at < 0 ? {
      id: `${sheetId}:auto-filter:column:${edit.columnId}`, columnId: edit.columnId, hiddenButton: false, showButton: true,
    } : columns[at];
    if (JSON.stringify(column.criteria) === JSON.stringify(edit.criteria)) return previous;
    const replacement = Object.freeze({ ...column, criteria: edit.criteria });
    if (at < 0) {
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
type FilterExtent = {reference?:string;columns?:readonly {criteria?:unknown}[]};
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
export function xlsxFilterEffectRows(worksheet: Record<string, any>, sharedStrings: readonly any[], styles: readonly any[] | undefined, dateSystem: '1900' | '1904' | 'strict1900') {
  const { excluded, unattributed } = xlsxFilterVisibility(worksheet);
  if (!unattributed.size) return excluded;
  const filters = prepareWorksheetFilters(worksheet,worksheet.autoFilter,sharedStrings,styles!,dateSystem);
  // Imported rows use a single hidden flag. Include a hidden row which
  // satisfies every active filter. If a criterion cannot be evaluated,
  // preserve the imported exclusion instead of guessing that the row passed.
  const unknownRange=[worksheet.autoFilter,...(worksheet.tables ?? []).map((table: any[])=>table.filter)]
    .some(filter=>filter && !filter.reference && filter.columns.some((column: Record<string, unknown>)=>column.criteria));
  if (unknownRange) return new Set([...excluded,...unattributed]);
  return filters.length ? new Set([...excluded,...[...unattributed].filter(row=>filters.some(filter=>filter.matches(row)!==true))]) : excluded;
}

// A table slicer may return from another editor with filter criteria and
// effective row flags but no rowVisibility extension or sheetPr.filterMode.
// Attribute only rows the old table criteria demonstrably excluded. Evaluate
// the old table before replacing its column, never the incoming selection.
export function previousTableFilterVisibility(sheet: Record<string, any>,table: Record<string, any>,sharedStrings: readonly any[],styles: readonly any[],dateSystem: '1900' | '1904' | 'strict1900',reapply=false,touched: Set<number> | undefined,ast: SpreadsheetSnapshot) {
  const previous=xlsxFilterVisibility(sheet);
  const previousFilter=table?.filter??(reapply?sheet.autoFilter:undefined);
  if(!previous.unattributed.size||!previousFilter?.reference)return previous;
  const active=prepareFilter(sheet,previousFilter,sharedStrings,styles,dateSystem,ast?.metadataCatalog?.richValues?.values,ast);
  if(!active)return previous;
  const manual=new Set(previous.manual),excluded=new Set(previous.excluded),unattributed=new Set(previous.unattributed);
  const others=[sheet.autoFilter,...sheet.tables.map((t: any[])=>t.filter)].filter(filter=>filter!==previousFilter)
    .filter(filter=>filter?.columns.some((column: Record<string, unknown>)=>column.criteria));
  const slicerOwned=table&&previousFilter.columns.filter((c: Record<string, any>)=>c.criteria).every((c: Record<string, any>)=>
    ast?.workbook.advancedData?.pivotLinks?.slicers?.some((link: Record<string, any>)=>link.kind==='table'&&link.tableId===table.numericId&&
      link.tableColumn===table.columns[c.columnId]?.id&&link.views.some((view: Record<string, any>)=>view.sheetPart===sheet.partPath)));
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
export function resolveImportedFilterRows(sheet: Record<string, any>,filter: Record<string, any>,previous: FilterVisibility,resolution: Record<string, any>){
  if(!resolution||!filter?.reference||!Array.isArray(resolution.manual)||!Array.isArray(resolution.filtered))
    throw new TypeError('请选择要保留隐藏的行。');
  const {start,end}=parseXlsxCellRangeReference(filter.reference);
  const seen=new Set(),manual=new Set(previous.manual),unattributed=new Set(previous.unattributed);
  const rows=new Map(sheet.rows.filter((r: Record<string, any>)=>r.hidden).map((r: Record<string, any>)=>[r.index,r]));
  for(const group of ['manual','filtered'])for(const index of resolution[group]){
    const row=rows.get(index) as Record<string, any>;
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

export function nextXlsxFilterVisibility(worksheet: Record<string, any>, autoFilter: any, sharedStrings: readonly any[], styles: readonly any[], dateSystem: '1900' | '1904' | 'strict1900', richValues: any[], ast: SpreadsheetSnapshot) {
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

function prepareWorksheetFilters(worksheet: Record<string, any>,autoFilter: any,sharedStrings: readonly any[],styles: readonly any[],dateSystem: '1900' | '1904' | 'strict1900',richValues?: any[],ast?: SpreadsheetSnapshot) {
  return [autoFilter,...(worksheet.tables ?? []).map((table: any[])=>table.filter)]
    .flatMap(filter=>prepareFilter(worksheet,filter,sharedStrings,styles,dateSystem,richValues!,ast!) ?? []);
}

export function editXlsxManualRowVisibility(worksheet: Record<string, any>, command: SpreadsheetEdit, visibility: Record<string, any>, sharedStrings: readonly any[], styles: readonly any[], dateSystem: '1900' | '1904' | 'strict1900') {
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

export function retainXlsxFilterVisibility(previous: Record<string, any>, parsed: Record<string, any>) {
  let worksheets;
  for (const [id, worksheet] of previous.worksheets) {
    if (!worksheet.filterVisibility) continue;
    const restored = parsed.worksheets.get(id);
    if (!restored || restored.opaqueSource || restored.filterVisibility
      || xlsxWorksheetFilterKey(worksheet.autoFilter,worksheet.tables)!==xlsxWorksheetFilterKey(restored.autoFilter,restored.tables)) continue;
    const before = worksheet.rows.filter((row: Record<string, unknown>) => row.hidden).map((row: Record<string, unknown>) => row.index);
    const after = restored.rows.filter((row: Record<string, unknown>) => row.hidden).map((row: Record<string, unknown>) => row.index);
    if (before.length !== after.length || before.some((row: unknown, index: number) => row !== after[index])) continue;
    worksheets ??= new Map(parsed.worksheets);
    worksheets.set(id, Object.freeze({ ...restored, filterVisibility: worksheet.filterVisibility }));
  }
  return worksheets ? Object.freeze({ ...parsed, worksheets }) : parsed;
}

function prepareFilter(worksheet: Record<string, any>, autoFilter: Record<string, any>, sharedStrings: readonly any[], styles: readonly any[], dateSystem: '1900' | '1904' | 'strict1900', richValues: any[], ast: SpreadsheetSnapshot) {
  if (!autoFilter?.reference) return;
  const range = parseXlsxCellRangeReference(autoFilter.reference);
  const start = range.start.row + 1;
  const end = range.end.row;
  const icon=autoFilter.columns.some((c: Record<string, any>)=>c.criteria?.kind==='icon')?filterIconReader(worksheet as Parameters<typeof filterIconReader>[0],dateSystem,ast):undefined;
  const columns = new Map(autoFilter.columns.filter((column: Record<string, any>) => column.criteria).map((column: Record<string, any>) => {
    const index = range.start.column + column.columnId;
    const criteria = column.criteria;
    const matches = criteria.kind === 'rich' ? compileRichFilter(criteria,richValues,
      rule=>compileCriteria({kind:'custom',conditions:[rule],missingValues:rule.value===undefined},styles),
      rule=>{
        const compare=compileCriteria({kind:'values',values:[],dateGroups:[rule]},styles);
        return (serial: unknown)=>{
          if(typeof serial!=='number')return;
          try{return compare('',xlsxSerialToDateTime(serial,dateSystem??'1900'))}
          catch{return}
        };
      }) : compileCriteria(criteria,styles,dateSystem);
    return [index, { criteria, matches, cells: new Map() }];
  }));
  if (!columns.size) return;
  for (const cell of worksheet.cells) {
    if (cell.row >= start && cell.row <= end && columns.has(cell.column)) {
      const column = columns.get(cell.column) as Record<string, any>;
      const value = column.criteria.kind === 'rich' ? cell.metadata?.richValue :
        column.criteria.kind==='icon'?iconValue(icon!(cell)):
        ['dynamic','top10','custom'].includes(column.criteria.kind)&&cell.content?.kind==='date'?xlsxIsoDateSerial(cell.content.iso,dateSystem):
        column.criteria.kind === 'color'
        ? xlsxCellFilterRgb(worksheet as XlsxWorksheetModel,cell,column.criteria.cellColor,ast) : filterValue(cell, sharedStrings);
      const date = column.criteria.dateGroups?.length || column.criteria.kind==='dynamic' ? filterCalendar(worksheet,cell,dateSystem,true) : undefined;
      column.cells.set(cell.row,{value,date});
    }
  }
  return {
    start, end,
    matches(row: number) {
      if (row < start || row > end) return true;
      let uncertain = false;
      for (const column of columns.values()) {
        const {value=(column as Record<string, any>).criteria.kind==='rich'?undefined:'',date} = (column as Record<string, any>).cells.get(row) ?? {};
        const result = value === missingCache ? undefined : (column as Record<string, any>).matches(value,date);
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

function filterValue(cell: XlsxWorksheetCellModel, sharedStrings: Record<string, any>) {
  const content = cell.content;
  if (!content) return cell.formula ? missingCache : '';
  if (content.kind === 'inlineString') return content.value.text;
  if (content.kind === 'sharedString') return sharedStrings[content.index]?.text ?? missingCache;
  if (content.kind === 'date') return content.iso;
  if (content.kind === 'error') return content.code;
  return content.value ?? '';
}

function filterCalendar(worksheet: Record<string, any>,cell: XlsxWorksheetCellModel,dateSystem: '1900' | '1904' | 'strict1900',explicit=false,format?: string) {
  const {content} = cell;
  if (content?.kind==='date') {
    const iso = /^(\d{4})-(\d\d)-(\d\d)(?:T(\d\d):(\d\d):(\d\d))?/u.exec(content.iso);
    if (iso) return {year:Number(iso[1]),month:Number(iso[2]),day:Number(iso[3]),
      hour:Number(iso[4] ?? 0),minute:Number(iso[5] ?? 0),second:Number(iso[6] ?? 0)};
  }
  if (content?.kind!=='number') return;
  const presentation = worksheet.cellPresentations.get(cell.reference);
  const previous = presentation?.temporal;
  const temporal = format===undefined && previous?.serial===content.value ? previous
    : xlsxCellDisplayPresentation(content,format ?? presentation?.resolvedStyle?.numberFormat?.code,dateSystem).temporal;
  if (temporal?.kind==='calendar' || temporal?.kind==='excel1900LeapDay') return temporal.value;
  if (explicit && !temporal) {
    try { return xlsxSerialToDateTime(content.value,dateSystem ?? '1900') }
    catch { return }
  }
}

export function xlsxFilterChoices(worksheet: XlsxWorksheetModel, columnId: number, sharedStrings: any[], styles: readonly any[], display: (...args: any[]) => any, dateSystem: '1900' | '1904' | 'strict1900' | undefined, tableId: string, ast: SpreadsheetSnapshot) {
  const filter = tableId ? worksheet?.tables.find((table: Record<string, unknown>)=>table.id===tableId)?.filter : worksheet?.autoFilter;
  if (!filter?.reference) return { choices: [] };
  const range = parseXlsxCellRangeReference(filter.reference);
  if (!Number.isSafeInteger(columnId) || columnId < 0 || columnId > range.end.column-range.start.column) {
    throw new RangeError('Invalid worksheet filter column');
  }
  const column = range.start.column + columnId;
  const active = filter.columns.find((item) => item.columnId === columnId);
  const valuesFilter = active?.criteria?.kind === 'values' ? active.criteria : undefined;
  const otherColumns = filter.columns.filter((item) => item.columnId !== columnId);
  const other = prepareFilter(worksheet,{ ...filter,columns:otherColumns },sharedStrings,styles,dateSystem!,ast?.metadataCatalog?.richValues?.values,ast);
  const selected = active?.criteria && prepareFilter(worksheet,{ ...filter,columns:[active] },sharedStrings,styles,dateSystem!,ast?.metadataCatalog?.richValues?.values,ast);
  let blanks = range.end.row-range.start.row;
  if (other) {
    blanks = 0;
    for (let row=other.start;row<=other.end;row++) if (other.matches(row) !== false) blanks++;
  }
  const choices = new Map();
  const colors = {fill:new Set(),font:new Set()};
  let numbers=0,texts=0;
  const monthGroups = new Map();
  const monthKey = (date: {year?:number;month?:number}) => String(date.year).padStart(4,'0')+'-'+String(date.month).padStart(2,'0');
  for (const cell of worksheet.cells) {
    if (cell.column !== column || cell.row <= range.start.row || cell.row > range.end.row || other?.matches(cell.row) === false) continue;
    for (const source of ['fill','font']) {
      const rgb=xlsxCellFilterRgb(worksheet,cell,source==='fill',ast);
      if(rgb&&/^[0-9A-F]{6}$/u.test(rgb))colors[source as keyof typeof colors].add('#'+rgb);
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
    const date = filterCalendar(worksheet,cell,dateSystem!,Boolean(valuesFilter?.dateGroups?.length),projected?.style?.numberFormat);
    if (date) {
      const key = monthKey(date);
      const month = monthGroups.get(key);
      if (month) { month.count++; month.selected ||= checked }
      else monthGroups.set(key,{key,year:date.year,month:date.month,count:1,selected:checked});
    }
    if (entry) { entry.count++; entry.selected ||= checked }
    else choices.set(folded,{ key,label:String(projected?.value ?? '') || key,count:1,selected:checked,
      ...(date?{date:{year:date.year,month:date.month,day:date.day}}:{}) });
  }
  if (active?.criteria?.kind === 'values') for (const key of active.criteria.values) {
    if (key===undefined) continue;
    const folded = key.toLocaleLowerCase('und');
    if (key && !choices.has(folded)) choices.set(folded,{ key,label:key,count:0,selected:true });
  }
  for (const group of valuesFilter?.dateGroups ?? []) {
    if (group.grouping!=='month') continue;
    const key = monthKey(group);
    if (!monthGroups.has(key)) monthGroups.set(key,{key,year:group.year,month:group.month,count:0,selected:true});
  }
  const result = [...choices.values()].sort((a,b) => comparison.compare(a.label,b.label));
  if (blanks > 0 || valuesFilter?.blank === true) result.push({
    key:'',label:'',count:blanks,selected:!selected || active.criteria.kind === 'values' && active.criteria.blank === true,
  });
  const title=worksheet.cells.find((c: XlsxWorksheetCellModel)=>c.row===range.start.row&&c.column===column);
  const rawTitle=title&&filterValue(title,sharedStrings);
  const header=String(display(range.start.row,column)?.value??(rawTitle===missingCache?'':rawTitle??''));
  return {choices:result,header,dateSystem,colors:{fill:[...colors.fill],font:[...colors.font]},
    columnType:monthGroups.size?'date':numbers>texts?'number':'text',months:[...monthGroups.values()].sort((left,right)=>left.key.localeCompare(right.key)) };
}

// Resolve each property separately. A higher-priority font rule does
// not suppress a fill from a lower-priority rule unless it stops evaluation.
export function xlsxCellFilterRgb(sheet: XlsxWorksheetModel,cell: XlsxWorksheetCellModel | undefined,fill: boolean,ast: Parameters<typeof conditionalMatches>[0] | undefined) {
  if(cell&&ast&&sheet.conditionalFormattingRules?.length){
    const value=filterValue(cell,ast.sharedStrings??[]);
    if(value!==missingCache){
      for(const rule of conditionalMatches(ast,sheet,cell,value)){
        const rgb=xlsxFilterRgb(rule.differentialStyle,fill);
        if(rgb)return rgb;
      }
    }
  }
  return xlsxFilterRgb(sheet.cellPresentations?.get(cell?.reference!)?.resolvedStyle,fill)??(fill?'FFFFFF':'000000');
}

// Choices in the sort dialog come from the same conditional formats as
// the sheet and the filter picker, even when no AutoFilter is installed.
export function xlsxSortPalette(worksheet: Record<string, any>, ast: SpreadsheetReadView, reference: string, column: number, hasHeader: boolean) {
  const {start,end}=parseXlsxCellRangeReference(reference);
  if(!Number.isSafeInteger(column)||column<start.column||column>end.column)throw new RangeError('排序列超出所选区域。');
  const colors={fill:new Set(),font:new Set()},icons=new Set();
  const icon=filterIconReader(worksheet as Parameters<typeof filterIconReader>[0],ast.workbook.properties.dateSystem,ast);
  const first=start.row+Number(hasHeader);
  let count=0;
  for(const cell of worksheet.cells) {
    if(cell.column!==column||cell.row<first||cell.row>end.row)continue;
    count++;
    for(const key of ['fill','font']){
      const rgb=xlsxCellFilterRgb(worksheet as XlsxWorksheetModel,cell,key==='fill',ast as SpreadsheetSnapshot | undefined);
      if(rgb)colors[key as keyof typeof colors].add('#'+rgb);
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

export function xlsxFilterRgb(style: Record<string, any> | undefined, cellColor: boolean) {
  const fill = style?.fill;
  const color = cellColor
    ? (fill?.pattern === 'solid' ? fill.foreground ?? fill.background : fill?.background)
    : style?.font?.color;
  return (color?.rgb ?? color?.sourceRgb)?.slice(-6).toUpperCase();
}

function compileCriteria(criteria: Record<string, any>,styles: Record<string, any>,dateSystem?: '1900' | '1904' | 'strict1900'): (value: any, date?: any, ...args: any[]) => boolean | undefined {
  if(criteria.kind==='icon'){
    if(criteria.iconSet==='NoIcons')return ()=>true;
    if(criteria.iconId===undefined)return (value: string)=>value==='';
    const key=criteria.iconSet+':'+criteria.iconId;
    return (value: string)=>value===key;
  }
  if(criteria.kind==='top10'){
    return (value: number)=>typeof value!=='number'?false:criteria.filterValue===undefined?undefined:
      criteria.top?value>=criteria.filterValue:value<=criteria.filterValue;
  }
  if(criteria.kind==='dynamic'){
    const {type}=criteria;
    if(type==='null')return ()=>true;
    if(/^M\d+$/u.test(type))return (_: unknown,date: Record<string, any>)=>date?.month===Number(type.slice(1));
    if(/^Q\d$/u.test(type))return (_: unknown,date: Record<string, any>)=>!!date&&Math.ceil(date.month/3)===Number(type.slice(1));
    const {from,until}=dateBounds(criteria,dateSystem!);
    return (value: number)=>{
      if(typeof value!=='number')return false;
      if(from===undefined)return;
      if(type==='aboveAverage')return value>from;
      if(type==='belowAverage')return value<from;
      if(until!==undefined)return value>=from&&value<until;
    };
  }
  // P1 permits an absent val. Never silently turn it into the empty string
  // or unhide rows whose previous filter result cannot be inferred.
  if (criteria.missingValues) return () => undefined;
  if (criteria.kind === 'color') {
    const color = xlsxFilterRgb(styles?.[criteria.differentialFormatId],criteria.cellColor);
    return (value: unknown) => color === undefined ? undefined : value === color;
  }
  if (criteria.kind === 'values') {
    const values = new Set(criteria.values.map((value: any) => value.toLocaleLowerCase('und')));
    const parts = ['year','month','day','hour','minute','second'];
    const groups = criteria.dateGroups.map((group: Record<string, any>)=>parts.slice(0,parts.indexOf(group.grouping)+1).map(part=>[part,group[part]]));
    const gregorian = !criteria.calendarType || ['none','gregorian'].includes(criteria.calendarType);
    return (value: string,date: any) => {
      if (value === '' && criteria.blank === true) return true;
      if (values.has(String(value).toLocaleLowerCase('und'))) return true;
      if (groups.length && !gregorian) return undefined;
      return Boolean(date && groups.some((group: any[])=>group.length && group.every(([part,value]: any[])=>date[part]===value)));
    };
  }
  if (criteria.kind !== 'custom') return () => undefined;
  const conditions = criteria.conditions.map(({ operator, value = '' }: Record<string, any>) => {
    const equality = operator === 'equal' || operator === 'notEqual';
    const wildcard = equality && /[*?~]/u.test(value) ? wildcardExpression(value) : undefined;
    const number = value.trim().length ? Number(value) : NaN;
    return (candidate: number) => {
      if (wildcard) return operator === 'equal' ? wildcard(String(candidate)) : !wildcard(String(candidate));
      if (Number.isFinite(number) && typeof candidate !== 'number') return false;
      const relative = Number.isFinite(number) ? candidate - number : comparison.compare(String(candidate), value);
      switch (operator) {
        case 'equal': return relative === 0;
        case 'notEqual': return relative !== 0;
        case 'greaterThan': return relative > 0;
        case 'greaterThanOrEqual': return relative >= 0;
        case 'lessThan': return relative < 0;
        case 'lessThanOrEqual': return relative <= 0;
      }
    };
  });
  return (value: any) => criteria.and ? conditions.every((matches: any) => matches(value)) : conditions.some((matches: any) => matches(value));
}
