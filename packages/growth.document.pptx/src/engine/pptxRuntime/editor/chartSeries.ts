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
import { omitUndefined, optionalField, itemAt } from '@mokrew/contracts/field-values';
import { pptxDictionary } from '../ast/dictionary.js';
import { chartWorkbookAstSource, readChartWorkbookSeries, readChartWorkbookValues } from '@mokrew/document/drawing/chart-workbook';
import type { ChartWorkbookAst } from '@mokrew/document/drawing/chart-workbook';
import { sheetColumn, sheetRange, sheetSeriesCell } from '@mokrew/document/sheet-layout';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { PptxChartSeriesSources, PptxChartSourceEdit, PptxChartLabelExtensions } from '../ast/chartSources.js';
import { withChartCache } from '../ast/chartSources.js';
import { canUsePptxLogScale } from '../ast/chartAppearance.js';

export type Series = Readonly<{
  index: number;
  order: number;
  name: string;
  nameFormula?: string;
  categoryFormula?: string;
  valueFormula?: string;
  bubbleFormula?: string;
  xValues?: readonly (number | string)[];
  categories: readonly string[];
  values: readonly (number | string)[];
  bubbleSizes: readonly (number | string)[];
  sources?: PptxChartSeriesSources;
  labelExtensions?: PptxChartLabelExtensions;
}>;
type Appearance = import('../ast/chartAppearance.js').PptxChartAppearance;
export type ChartDrawing = Readonly<{
  type: string;
  graphicUri?: string;
  chartType: string;
  plotOptions?: Readonly<{ grouping?: string }>;
  title?: string;
  titleFormula?: string;
  sourceWorkbook?: NonNullable<import('../presentationTypes.js').PresentationDrawing['sourceWorkbook']>;
  chartAppearance?: Appearance;
  workbookAst?: ChartWorkbookAst;
  plots?: NonNullable<import('../presentationTypes.js').PresentationDrawing['plots']>;
  series: readonly Series[];
}>;
type RowCell = NonNullable<import('../presentationTypes.js').PresentationEdit['changes']>[number];

// Allow only new points directly below an existing chart source. Existing
// cells, formulas and independent columns stay under the normal edit guards.
export function appendChartSourceRows(chart:ChartDrawing,changes:readonly RowCell[]) {
  const book=chart.workbookAst;
  const sheet=book?.sheets.find(item=>item.name===changes[0]?.sheet);
  if (!book || !sheet || book.signed || sheet.protected || !categoryValue.has(chart.chartType)) {
    throw new Error('Chart row append requires an editable local category chart');
  }
  let last=0;
  for(const key of Object.keys(sheet.cells)) last=Math.max(last,sheetRange(key)?.start.row??0);
  const columns = new Map<number,number>();
  const valid = new Set<number>();
  for(const series of chart.series) {
    const a=sheetRange(series.categoryFormula??''), b=sheetRange(series.valueFormula??'');
    if(a?.sheet!==sheet.name || b?.sheet!==sheet.name || !a || !b || a.start.column!==a.end.column ||
        b.start.column!==b.end.column || a.end.row!==last || b.end.row!==last || a.start.row!==b.start.row ||
        series.sources?.categories?.kind!=='strRef' || series.sources.values?.kind!=='numRef') continue;
    columns.set(b.end.column,a.end.column);
    valid.add(a.end.column);
  }
  const rows = new Map<number,Set<number>>();
  const cells:Record<string, (typeof sheet.cells)[string]> = Object.assign(pptxDictionary(), sheet.cells);
  const target = changes.map(({sheet:name,cell,expected,value})=>{
    const range=typeof cell==='string' && sheetRange(cell);
    const address=range && range.start;
    if(!address || sheetColumn(address.column)+address.row!==cell || expected!==null || sheet.name!==name
        || address.row<=last || Object.hasOwn(cells,cell)) throw new Error('Invalid or occupied chart append address');
    const {column,row}=address;
    if (valid.has(column) ? typeof value!=='string' || !value.trim() || value.length>32767 ||
          /[\0-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]/u.test(value)
        : !columns.has(column) || !Number.isFinite(value)) throw new Error('Invalid chart append column or value');
    const group=rows.get(row)??new Set<number>();
    group.add(column);
    rows.set(row,group);
    cells[cell]=Object.freeze({value,formula:false});
    return Object.freeze({sheet:name,cell,value});
  });
  for (const [row,added] of [...rows].sort(([a],[b])=>a-b)) {
    if(row!==++last || [...added].some(col=>!added.has(columns.get(col)??col))) {
      throw new Error('Chart appends require consecutive rows with a category');
    }
  }
  const next=Object.freeze({...sheet,cells:Object.freeze(cells),
    ...(sheet.insertableRows && {insertableRows:Object.freeze([...sheet.insertableRows,...[...rows.keys()].sort((a,b)=>a-b)])})});
  return {book:Object.freeze({...book,sheets:Object.freeze(book.sheets.map(item=>item===sheet?next:item))}),
    changes:Object.freeze(target)};
}

type SeriesAction = Readonly<{kind:'presentation.setChartSeriesSource'; action:'transpose'|'earlier'|'later'|'remove'; seriesIndex:number}>;
type ChartSourceCommand = Readonly<{ slideId: string; shapeId: string }> & (
  SeriesAction |
  Readonly<{ kind: 'presentation.setChartSeriesSource'; sourceRange:string; categoryRange?:string; seriesIndex: number }> |
  Readonly<{ kind: 'presentation.addChartSeries'; sourceRange:string; nameRange: string }>);
type SourceValueEdit = Readonly<{
  index: number; name?: string; categories?: readonly string[]; values?: readonly (number | string)[];
  xValues?: readonly (number | string)[]; bubbleSizes?: readonly (number | string)[];
}>;

const sourceFields = { name: 'nameFormula', categories: 'categoryFormula', values: 'valueFormula', xValues: 'categoryFormula', bubbleSizes: 'bubbleFormula' } as const;
const sourceKeys = ['name', 'categories', 'values', 'xValues', 'bubbleSizes'] as const satisfies readonly (keyof typeof sourceFields)[];
const categoryValue = new Set(['bar', 'bar-3d', 'line', 'line-3d', 'pie', 'pie-3d', 'doughnut', 'area', 'area-3d',
  'radar', 'stock', 'surface', 'surface-3d', 'of-pie']);

export function editPptxAstChartSeries(chart: ChartDrawing, command: ChartSourceCommand, trackReferences=false) {
  if (chart.type !== 'chart') throw new TypeError('PPTX shape is not an editable chart: ' + command.shapeId);
  const source = chart.workbookAst && chartWorkbookAstSource(chart.workbookAst);
  if (!source) throw new Error('PPTX chart source edit requires an embedded workbook');
  if ((chart.plots?.length ?? 0) > 1 || !categoryValue.has(chart.chartType)) {
    throw new Error('PPTX chart source edit requires one category/value plot');
  }
  if ('action' in command) return arrangeSeries(chart,command);
  const formula = requiredText(command.sourceRange, 'series source range');
  const target = { slideId: command.slideId, shapeId: command.shapeId };
  if (command.kind === 'presentation.addChartSeries') {
    const first = chart.series[0];
    const categoryCount = first?.sources?.categories?.cache?.count;
    if (!chart.chartAppearance?.canAddSeries || !first || !categoryCount) {
      throw new Error('PPTX chart series insertion requires an unstacked plot with a shared local category range');
    }
    const nameFormula = requiredText(command.nameRange, 'series name cell');
    const read = readChartWorkbookSeries(source, nameFormula, formula, categoryCount);
    const values = Object.freeze(read.values);
    const index = nextIdentity(chart.series, 'index');
    const order = nextIdentity(chart.series, 'order');
    const appended: Series = Object.freeze({
      index, order, name: read.name, nameFormula, ...optionalField('categoryFormula', first.categoryFormula), valueFormula: formula,
      categories: first.categories, values, bubbleSizes: Object.freeze([]),
      sources: Object.freeze({
        name: withChartCache({ kind: 'strRef', formula: nameFormula }, [read.name]),
        categories: first.sources?.categories,
        values: withChartCache({ kind: 'numRef', formula }, values),
      }),
    });
    const edit: PptxChartSourceEdit = Object.freeze({
      ...target, kind: 'insertChartSeries', seriesIndex: index, order, nameFormula, name: read.name, valueFormula: formula, values,
    });
    return { drawing: withSeries(chart, [...chart.series, appended], index), edit };
  }
  const { seriesIndex } = command;
  if (!Number.isSafeInteger(seriesIndex) || seriesIndex < 0) throw new TypeError('PPTX seriesIndex must be nonnegative');
  const previous = chart.series.find(series => series.index === seriesIndex);
  if (!previous) throw new Error('PPTX chart series was not found: ' + seriesIndex);
  const numbers = previous.sources?.values;
  const categoryCount = previous.sources?.categories?.cache?.count;
  if (numbers?.kind !== 'numRef' || numbers.formula === undefined || !numbers.cache || categoryCount === undefined) {
    throw new Error('PPTX chart series requires a native numeric reference and category cache');
  }
  if (command.categoryRange!==undefined) {
    const categoryFormula=requiredText(command.categoryRange,'category range');
    const categories=previous.sources?.categories;
    const a=sheetRange(categoryFormula), b=sheetRange(formula);
    const oldA=sheetRange(categories?.formula??''),oldB=sheetRange(numbers.formula);
    if(categories?.kind!=='strRef' || !categories.cache || !a?.sheet || !b || !oldA || !oldB ||
        a.sheet!==b.sheet || a.sheet!==oldA.sheet || b.sheet!==oldB.sheet || numbers.references || categories.references ||
        a.start.row!==b.start.row || a.end.row!==b.end.row || [a,b].some((r,i)=>{
          const old=i===0?oldA:oldB;
          return r.end.column!==r.start.column || r.start.column!==old.start.column || old.start.column!==old.end.column
            || r.start.row!==old.start.row || r.end.row<=old.end.row || r.end.row-old.end.row>256;
        })) throw new Error('Expected a longer local category and value range on the same chart columns');
    const get=source(a.sheet);
    const labels:string[]=[], values:(number|'')[]=[];
    for (let row=a.start.row;row<=a.end.row;row++) {
      const label=get(row,a.start.column),cell=get(row,b.start.column);
      const value = cell?.value;
      if (typeof label?.value!=='string' || !label.value.trim() || cell && (typeof value !== 'number' || !Number.isFinite(value))) {
        throw new Error('The chart range requires text labels and numeric or empty values');
      }
      labels.push(label.value);
      values.push(typeof value === 'number' ? value : '');
    }
    const names=Object.freeze(labels), data=Object.freeze(values);
    const next=Object.freeze({...previous,categories:names,values:data,categoryFormula,valueFormula:formula,
      sources:Object.freeze({...previous.sources,categories:withChartCache({...categories,formula:categoryFormula},names),
        values:withChartCache({...numbers,formula},data)})});
    const drawing=withSeries(chart,chart.series.map(s=>s===previous?next:s),seriesIndex);
    const edit:PptxChartSourceEdit=Object.freeze({...target,kind:'chartSeriesSource',seriesIndex,formula,
      values:data,categoryFormula,categories:names});
    return {drawing,edit};
  }
  const values = Object.freeze(readChartWorkbookValues(source, formula, categoryCount));
  if (numbers.formula === formula && previous.values.length === values.length
    && previous.values.every((value, index) => value === values[index])) return undefined;
  // Office extension references use absolute addresses even if an editor
  // supplies a relative local range. Only move mirrors of this source.
  const range = numbers.references && sheetRange(formula);
  const addr = (cell: {row:number;column:number}) => '$' + sheetColumn(cell.column) + '$' + cell.row;
  const absolute = range?.sheet ? formula.slice(0,formula.lastIndexOf('!')+1) + addr(range.start)
    + (addr(range.end) === addr(range.start) ? '' : ':' + addr(range.end)) : formula;
  const mirrors = numbers.references && Object.freeze(Object.fromEntries(Object.entries(numbers.references)
    .map(([key,value]) => [key, value === numbers.formula ? absolute : value])));
  const changes = mirrors ? {references:mirrors} : {};
  const pointIndices = trackReferences && numbers.formula !== formula ?
    trackingIndices(numbers.formula,formula,numbers.cache.count ?? previous.values.length,values.length) : undefined;
  const labels=previous.labelExtensions;
  const next = Object.freeze(omitUndefined({ ...previous, valueFormula: formula, values,
    ...(pointIndices && labels?.points ? {labelExtensions:moveLabels(labels,pointIndices)} : {}),
    sources: Object.freeze({ ...previous.sources, values: withChartCache({ ...numbers, ...changes, formula }, values) }),
  }));
  const edit: PptxChartSourceEdit = Object.freeze({ ...target, kind: 'chartSeriesSource', seriesIndex, formula, values, ...changes,
    ...(pointIndices ? {pointIndices} : {}) });
  const updated = withSeries(chart, chart.series.map(series => series === previous ? next : series), seriesIndex);
  return {drawing:pointIndices ? trackPoints(updated,seriesIndex,pointIndices) : updated, edit};
}

// The stored array is indexed by the old local point index. -1 means that
// the corresponding workbook cell is no longer selected by the new formula.
function trackingIndices(before:string,after:string,count:number,size:number) {
  const from=sheetRange(before),to=sheetRange(after);
  if (!from || !to || count>1048576) throw new Error('Invalid chart tracking reference');
  const positions = new Map<string,number>();
  for(let i=0;i<size;i++) {
    const cell=sheetSeriesCell(to,i);
    if(!cell) throw new Error('Invalid chart tracking range');
    positions.set(cell.reference,i);
  }
  return Object.freeze(Array.from({length:count},(_,i)=>{
    const cell=sheetSeriesCell(from,i);
    if(!cell) throw new Error('Invalid chart tracking source');
    return from.sheet?.toLowerCase()===to.sheet?.toLowerCase() ? positions.get(cell.reference) ?? -1 : -1;
  }));
}

function movePoint<T extends {index?:number}>(point:T,indices:readonly number[]) {
  const index=point.index === undefined ? undefined : indices[point.index];
  return index===undefined || index<0 ? [] : [Object.freeze({...point,index})];
}
function moveLabels(labels:PptxChartLabelExtensions,indices:readonly number[]) {
  const { points: previous, ...shared } = labels;
  const points = previous?.flatMap(item => movePoint(item, indices));
  if (points?.length) return Object.freeze({ ...shared, points: Object.freeze(points) });
  // A rebind can leave group and range settings without any point overrides.
  // Keep the same optional fields as the parser produces on reopen.
  return shared.group || shared.range ? Object.freeze(shared) : undefined;
}
function trackPoints(chart:ChartDrawing,index:number,indices:readonly number[]) {
  const appearance=chart.chartAppearance;
  if(!appearance?.series) return chart;
  const series=appearance.series.map(item=>{
    if(item.index!==index) return item;
    const result={...item,points:Object.freeze(item.points.flatMap(point=>movePoint(point,indices)))};
    const remap = <T>(points: Readonly<Record<number,T>> | undefined) => {
      if (!points) return;
      const values: Record<number,T> = {};
      for (const [key, value] of Object.entries(points)) {
        const id = indices[Number(key)];
        if (id !== undefined && id >= 0) values[id] = value;
      }
      return Object.keys(values).length ? Object.freeze(values) : undefined;
    };
    const colors = remap(item.pointColors), paints = remap(item.pointPaints), markers = remap(item.pointMarkers);
    if (colors) result.pointColors = colors; else delete result.pointColors;
    if (paints) result.pointPaints = paints; else delete result.pointPaints;
    if (markers) result.pointMarkers = markers; else delete result.pointMarkers;
    return Object.freeze(result);
  });
  return Object.freeze({...chart,chartAppearance:Object.freeze({...appearance,series:Object.freeze(series)})});
}

// Blank chart slots still occupy a worksheet address. Only a native cache
// point is eligible for point formatting or selection.
function chartPointIndices(item: Series) {
  const points = item.sources?.values?.cache?.levels[0];
  return Object.freeze(points ? points.map(point => point.index) :
    item.values.flatMap((value, index) => value === '' ? [] : [index]));
}

export function dataSeriesAppearance(appearance: Appearance, series: readonly Series[]) {
  const byIndex = new Map(series.map(item => [item.index, item]));
  return Object.freeze({ ...appearance, logScaleAllowed:canUsePptxLogScale(series,appearance.scale),
    ...(appearance.series && { series: Object.freeze(appearance.series.map(entry => {
      const item = byIndex.get(entry.index);
      return item ? Object.freeze({ ...entry, indices:chartPointIndices(item) }) : entry;
    })) }) });
}

function sharedCategories(chart: ChartDrawing, series: readonly Series[]) {
  const appearance = chart.chartAppearance;
  const expected = appearance?.plot === 'column' ? 'clustered' : 'standard';
  const first = series[0];
  const reference = first?.sources?.categories;
  const formula = reference?.formula;
  const count = reference?.cache?.count;
  const range = formula && sheetRange(formula);
  return !!appearance?.plot && !appearance.filterIssue && (chart.plotOptions?.grouping ?? expected) === expected
    && !!range && !!range.sheet && !!count && (range.start.row === range.end.row || range.start.column === range.end.column)
    && range.end.row - range.start.row + range.end.column - range.start.column + 1 === count
    && series.every(s => s.sources?.categories?.kind === reference?.kind && s.categoryFormula === formula
      && s.sources?.categories?.cache?.count === count);
}

function withSeries(chart: ChartDrawing, series: readonly Series[], index: number): ChartDrawing {
  const drawing = { ...chart, series: Object.freeze(series) };
  const appearance = chart.chartAppearance;
  if (!appearance) return Object.freeze(drawing);
  const data = series.find(item => item.index === index);
  if (!data) return Object.freeze(drawing);
  const previous = appearance.series?.find(item => item.index === index);
  const selected = Object.freeze({ points: Object.freeze([]), ...previous, index, indices: chartPointIndices(data) });
  const existing = (appearance.series ?? []).map(item => item.index === index ? selected : item);
  const logScaleAllowed = canUsePptxLogScale(series, appearance.scale);
  return Object.freeze({ ...drawing, chartAppearance: Object.freeze({
    ...appearance, logScaleAllowed, series: Object.freeze(previous ? existing : [...existing, selected]),
    canAddSeries: sharedCategories(chart, series),
    canFilterSeries: chart.graphicUri === OOXML_NAMESPACE.chart && series.length > 1,
  }) });
}

function nextIdentity(series: readonly Series[], field: 'index' | 'order'): number {
  const values = series.map(item => item[field]);
  const next = Math.max(...values) + 1;
  if (new Set(values).size !== values.length || !values.every(value => Number.isInteger(value) && value >= 0) || next > 0xffffffff) {
    throw new Error('PPTX chart series has invalid or exhausted identities');
  }
  return next;
}

function requiredText(value: string, field: string): string {
  if (typeof value !== 'string' || !value.trim()) throw new TypeError('PPTX ' + field + ' must be nonempty');
  return value.trim();
}

export function updatePptxNativeChartCache(series: Series, change: SourceValueEdit): PptxChartSeriesSources | undefined {
  if (!series.sources) return undefined;
  const sources = { ...series.sources };
  for (const key of sourceKeys) {
    const value = change[key];
    const field = key === 'values' && sources.yValues ? 'yValues' : key;
    const source = sources[field];
    if (source && value !== undefined) sources[field] = withChartCache(source, typeof value === 'string' ? [value] : value);
  }
  return Object.freeze(sources);
}

// Resolve bound worksheet cells through the live chart AST. Never infer a
// missing coordinate from a cached point's display index or open the package.
export function pptxSeriesForWorkbookCells(chart: ChartDrawing, values: Readonly<Record<string, string | number>>, requireAll = true) {
  const handled = new Set<string>();
  function cellValues(formula: string | undefined, current: readonly (string | number)[], asText = false) {
    if (!formula) return;
    const range = sheetRange(formula);
    if (!range?.sheet) return;
    let updated: (string | number)[] | undefined;
    for (const [index, before] of current.entries()) {
      const address: ReturnType<typeof sheetSeriesCell> = sheetSeriesCell(range, index);
      if (!address) break;
      const key = address.sheet.toLowerCase() + '!' + address.reference;
      if (!Object.hasOwn(values, key)) continue;
      const value = values[key];
      if (value === undefined) continue;
      const original = chart.workbookAst?.sheets.find(sheet => sheet.name.toLowerCase() === address.sheet.toLowerCase())
        ?.cells[address.reference]?.value;
      if (before !== (asText ? String(original) : original ?? '')) {
        throw new Error('PPTX chart cache does not match the edited worksheet cell: ' + address.reference);
      }
      handled.add(key);
      updated ??= [...current];
      updated[index] = asText ? String(value) : value;
    }
    return updated;
  }
  const xy = chart.chartType === 'scatter' || chart.chartType === 'bubble';
  const series = chart.series.map(item => {
    const name = cellValues(item.nameFormula, [item.name], true);
    const labels = xy ? undefined : cellValues(item.categoryFormula, item.categories, true);
    const xValues = xy && cellValues(item.categoryFormula, item.xValues ?? []);
    const sizes = cellValues(item.bubbleFormula, item.bubbleSizes ?? []);
    return {
      index: item.index, values: cellValues(item.valueFormula, item.values) ?? item.values,
      ...(name ? { name: name[0] } : {}),
      ...(labels ? { categories: labels } : {}),
      ...(xValues ? { xValues } : {}),
      ...(sizes ? { bubbleSizes: sizes } : {}),
    };
  });
  const title = cellValues(chart.titleFormula, [chart.title ?? ''], true);
  if (requireAll && Object.keys(values).some(key => !handled.has(key))) {
    throw new Error('A worksheet cell is outside the editable chart ranges');
  }
  return { series, ...(title ? { title: title[0] } : {}) };
}

export function capturePptxChartWorkbookCells(chart: ChartDrawing, series: readonly SourceValueEdit[],
    positions: ReadonlyMap<number, number>, titleFormula?: string, title?: string) {
  if (chart.sourceWorkbook?.kind !== 'embedded') return undefined;
  const cells: Record<string, string | number> = {};
  const numericPoints = new Map<string, number | string>();
  const add = (formula: string | undefined, data: readonly (number | string)[], previous: readonly (number | string)[], numeric = false) => {
    const range = formula ? sheetRange(formula) : undefined;
    if (!formula) return;
    if (!range?.sheet) throw new Error('PPTX chart workbook source must be a local cell range: ' + formula);
    const rows = range.end.row - range.start.row;
    const columns = range.end.column - range.start.column;
    if ((rows > 0 && columns > 0) || data.length !== rows + columns + 1) {
      throw new Error('PPTX chart values must match the dimensions of the source range: ' + formula);
    }
    for (const [offset, value] of data.entries()) {
      if (value === previous[offset]) continue;
      const target = sheetSeriesCell(range, offset);
      if (!target) throw new Error('PPTX chart value falls outside the source range');
      const address = target.reference;
      const key = range.sheet.toLowerCase() + '!' + address;
      if (Object.hasOwn(cells, key) && cells[key] !== value) throw new Error('PPTX chart series have conflicting values at ' + address);
      if (numeric && offset < previous.length && (value === '' || previous[offset] === '')) {
        numericPoints.set(key,itemAt(previous, offset));
      }
      cells[key] = value;
    }
  };
  for (const change of series) {
    const position = positions.get(change.index);
    const previous = position === undefined ? undefined : chart.series[position];
    if (!previous) continue;
    for (const key of sourceKeys) {
      const value = change[key];
      if (value === undefined) continue;
      const before = previous[key] ?? [];
      const data = typeof value === 'string' ? [value] : value;
      const original = typeof before === 'string' ? [before] : before;
      if (key === 'categories' && previous.sources?.categories?.kind === 'numRef') {
        if (data.some(item => !String(item).trim() || !Number.isFinite(Number(item)))) {
          throw new TypeError('Chart numeric categories require finite values');
        }
        add(previous.categoryFormula, data.map(Number), original.map(Number));
      } else add(previous[sourceFields[key]], data, original, key === 'values' && previous.sources?.values?.kind === 'numRef');
    }
  }
  if (title !== undefined && titleFormula) add(titleFormula, [title], []);
  return Object.keys(cells).length ? {values:Object.freeze(cells),numericPoints} : undefined;
}

function transposeSeries(chart:ChartDrawing, series:Series[]) {
  const first=itemAt(series, 0);
  const category=sheetRange(first.categoryFormula??'');
  const count=first.categories.length;
  const appearance=chart.chartAppearance;
  if (!category?.sheet || !count || count>255 || !chart.workbookAst || !appearance?.canAddSeries ||
      series.some(item=>item.labelExtensions?.range || item.labelExtensions?.points || item.labelExtensions?.group?.fields) ||
      appearance.series?.some(item=>item.points.length || item.trend || item.errors || item.complexTrend ||
        item.complexErrors || item.pointMarkers || item.pointColors || item.pointPaints)) {
    throw new Error('Switch rows and columns requires a single shared category range without point-specific data or statistics');
  }
  const source=chartWorkbookAstSource(chart.workbookAst);
  const row=category.start.row, col=category.start.column;
  const vertical=category.start.column===category.end.column && (count>1 || sheetRange(first.nameFormula??'')?.start.row===row-1);
  const addr=(r:number,c:number)=>'$'+sheetColumn(c)+'$'+r;
  const prefix="'"+category.sheet.replaceAll("'","''")+"'!";
  const formula=(r:number,c:number,endRow=r,endColumn=c)=>prefix+addr(r,c)+(r===endRow&&c===endColumn?'':':'+addr(endRow,endColumn));
  const same=(actual:string|undefined,expected:string)=>{
    const a=sheetRange(actual??''), b=sheetRange(expected);
    return a && b && a.sheet===b.sheet && a.start.row===b.start.row && a.start.column===b.start.column &&
      a.end.row===b.end.row && a.end.column===b.end.column;
  };
  // The header and category cells become each other's source. Verify the
  // entire rectangle so unrelated cells are never pulled into a transposition.
  for (const [i,item] of series.entries()) {
    const name=vertical?formula(row-1,col+i+1):formula(row+i+1,col-1);
    const values=vertical?formula(row,col+i+1,row+count-1,col+i+1):formula(row+i+1,col,row+i+1,col+count-1);
    if (!same(item.nameFormula,name) || !same(item.valueFormula,values) ||
      item.sources?.categories?.kind!=='strRef' || item.sources.name?.kind!=='strRef' ||
      item.sources.values?.kind!=='numRef' || !first.categoryFormula || !same(item.categoryFormula,first.categoryFormula)) {
      throw new Error('Switch rows and columns requires a contiguous rectangular source in worksheet order');
    }
  }
  const n=series.length;
  const categoryFormula=vertical?formula(row-1,col+1,row-1,col+n):formula(row+1,col-1,row+n,col-1);
  const categories = Object.freeze(series.map(item => {
    if (!item.nameFormula || !item.valueFormula) throw new Error('PPTX chart series source is missing');
    return readChartWorkbookSeries(source, item.nameFormula, item.valueFormula, count).name;
  }));
  const firstNew=nextIdentity(series,'index');
  return Array.from({length:count},(_,i)=>{
    const nameFormula=vertical?formula(row+i,col):formula(row,col+i);
    const valueFormula=vertical?formula(row+i,col+1,row+i,col+n):formula(row+1,col+i,row+n,col+i);
    const current=readChartWorkbookSeries(source,nameFormula,valueFormula,n);
    const values=Object.freeze(current.values);
    // The compiler replaces only tx, cat and val on a retained c:ser. Its
    // series-level labels stay with that identity, never with a new row.
    const index=series[i]?.index??firstNew+i-n;
    const labels=series[i]?.labelExtensions;
    return Object.freeze({index,order:i,name:current.name,nameFormula,categoryFormula,valueFormula,categories,values,
      ...(labels && {labelExtensions:labels}),
      bubbleSizes:Object.freeze([]),sources:Object.freeze({
        name:withChartCache({kind:'strRef',formula:nameFormula},[current.name]),
        categories:withChartCache({kind:'strRef',formula:categoryFormula},categories),
        values:withChartCache({kind:'numRef',formula:valueFormula},values),
      })});
  });
}

function arrangeSeries(chart:ChartDrawing,command:SeriesAction & {slideId:string;shapeId:string}) {
  const appearance=chart.chartAppearance;
  if (!appearance?.series || !chart.series.length || appearance.hiddenSeries?.length ||
    !['earlier','later','remove','transpose'].includes(command.action) || new Set(chart.series.map(item=>item.index)).size!==chart.series.length)
    throw new Error('Select one visible unfiltered chart series');
  const rows=[...chart.series].sort((a,b)=>a.order-b.order);
  const at=rows.findIndex(item=>item.index===command.seriesIndex);
  if (at<0) throw new Error('PPTX chart series was not found');
  const transposed=command.action==='transpose'?transposeSeries(chart,rows):undefined;
  if (!transposed) {
    const selected = itemAt(rows.splice(at, 1), 0);
    if (command.action==='remove') {
      if (!rows.length) throw new Error('Keep at least one chart series');
    } else {
      const destination=at+(command.action==='earlier'?-1:1);
      if (destination<0 || destination>rows.length) throw new Error('Cannot move past the last chart series');
      rows.splice(destination,0,selected);
    }
  }
  const series=Object.freeze(transposed??rows.map((item,order)=>Object.freeze({...item,order})));
  const styles=Object.freeze(series.map(item=>{
    const style=appearance.series.find(entry=>entry.index===item.index);
    return Object.freeze({points:Object.freeze([]),...style,index:item.index,
      indices:transposed || !style ? chartPointIndices(item) : style.indices});
  }));
  const next=Object.freeze({...appearance,series:styles,canAddSeries:sharedCategories(chart,series),canFilterSeries:chart.graphicUri===OOXML_NAMESPACE.chart&&series.length>1,
    logScaleAllowed:canUsePptxLogScale(series,appearance.scale)});
  const edit:PptxChartSourceEdit=Object.freeze({kind:'chartSeriesOrder',slideId:command.slideId,shapeId:command.shapeId,
    indices:Object.freeze(series.map(item=>item.index)),
    ...(transposed?{bindings:Object.freeze(transposed.map(({nameFormula,categoryFormula,valueFormula,name,categories,values})=>
      Object.freeze({nameFormula,categoryFormula,valueFormula,name,categories,values})))}:{})});
  return {drawing:Object.freeze({...chart,chartAppearance:next,series}),edit};
}
