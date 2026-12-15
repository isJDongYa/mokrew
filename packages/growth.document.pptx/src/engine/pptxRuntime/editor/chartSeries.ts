import { chartWorkbookAstSource, readChartWorkbookSeries, readChartWorkbookValues } from '@mokrew/document/drawing/chart-workbook';
import type { ChartWorkbookAst } from '@mokrew/document/drawing/chart-workbook';
import { sheetColumn, sheetRange, sheetSeriesCell } from '@mokrew/document/sheet-layout';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { PptxChartSeriesSources, PptxChartSourceEdit } from '../ast/chartSources.js';
import { withChartCache } from '../ast/chartSources.js';
import { canUsePptxLogScale } from '../ast/chartAppearance.js';

type Series = Readonly<{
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
}>;
type Appearance = Readonly<{
  canAddSeries?: boolean;
  hiddenSeries?: readonly number[];
  scale?: Readonly<{ min?: number; max?: number }>;
  series?: readonly Readonly<{ index: number; indices: readonly number[]; points: readonly unknown[]; trend?:unknown;
    errors?:unknown; pointMarkers?:unknown; pointColors?:unknown; pointPaints?:unknown; complexTrend?:boolean; complexErrors?:boolean }>[];
}>;
type ChartDrawing = Readonly<{
  type: string;
  graphicUri?: string;
  chartType: string;
  title?: string;
  titleFormula?: string;
  sourceWorkbook?: Readonly<{ kind: string; partPath?: string }>;
  chartAppearance?: Appearance;
  workbookAst?: ChartWorkbookAst;
  plots?: readonly Readonly<{ series: readonly Series[] }>[];
  series: readonly Series[];
}>;
type SeriesAction = Readonly<{kind:'presentation.setChartSeriesSource'; action:'transpose'|'earlier'|'later'|'remove'; seriesIndex:number}>;
type ChartSourceCommand = Readonly<{ slideId: string; shapeId: string }> & (
  SeriesAction |
  Readonly<{ kind: 'presentation.setChartSeriesSource'; sourceRange:string; seriesIndex: number }> |
  Readonly<{ kind: 'presentation.addChartSeries'; sourceRange:string; nameRange: string }>);
type SourceValueEdit = Readonly<{
  index: number; name?: string; categories?: readonly string[]; values?: readonly (number | string)[];
  xValues?: readonly (number | string)[]; bubbleSizes?: readonly (number | string)[];
}>;

const sourceFields = { name: 'nameFormula', categories: 'categoryFormula', values: 'valueFormula', xValues: 'categoryFormula', bubbleSizes: 'bubbleFormula' } as const;
const categoryValue = new Set(['bar', 'bar-3d', 'line', 'line-3d', 'pie', 'pie-3d', 'doughnut', 'area', 'area-3d',
  'radar', 'stock', 'surface', 'surface-3d', 'of-pie']);

export function editPptxAstChartSeries(chart: ChartDrawing, command: ChartSourceCommand) {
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
      index, order, name: read.name, nameFormula, categoryFormula: first.categoryFormula, valueFormula: formula,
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
  const next = Object.freeze({ ...previous, valueFormula: formula, values,
    sources: Object.freeze({ ...previous.sources, values: withChartCache({ ...numbers, ...changes, formula }, values) }),
  });
  const edit: PptxChartSourceEdit = Object.freeze({ ...target, kind: 'chartSeriesSource', seriesIndex, formula, values, ...changes });
  return { drawing: withSeries(chart, chart.series.map(series => series === previous ? next : series), seriesIndex), edit };
}

function withSeries(chart: ChartDrawing, series: readonly Series[], index: number): ChartDrawing {
  const drawing = { ...chart, series: Object.freeze(series) };
  const appearance = chart.chartAppearance;
  if (!appearance) return Object.freeze(drawing);
  const data = series.find(item => item.index === index)!;
  const previous = appearance.series?.find(item => item.index === index);
  const selected = Object.freeze({ points: Object.freeze([]), ...previous, index, indices: Object.freeze(data.values.map((_, position) => position)) });
  const existing = (appearance.series ?? []).map(item => item.index === index ? selected : item);
  const logScaleAllowed = canUsePptxLogScale(series, appearance.scale);
  return Object.freeze({ ...drawing, chartAppearance: Object.freeze({
    ...appearance, logScaleAllowed, series: Object.freeze(previous ? existing : [...existing, selected]),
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
  for (const key of Object.keys(sourceFields) as (keyof typeof sourceFields)[]) {
    const value = change[key];
    const field = key === 'values' && sources.yValues ? 'yValues' : key;
    const source = sources[field];
    if (source && value !== undefined) sources[field] = withChartCache(source, typeof value === 'string' ? [value] : value);
  }
  return Object.freeze(sources);
}

// Resolve bound worksheet cells through the live chart AST. Never infer a
// missing coordinate from a cached point's display index or open the package.
export function pptxSeriesForWorkbookCells(chart: ChartDrawing, values: Readonly<Record<string, string | number>>) {
  const handled = new Set<string>();
  function cellValues(formula: string | undefined, current: readonly (string | number)[], asText = false) {
    if (!formula) return;
    const range = sheetRange(formula);
    if (!range?.sheet) return;
    let updated: (string | number)[] | undefined;
    for (const [index, before] of current.entries()) {
      const address = sheetSeriesCell(range, index);
      if (!address) break;
      const key = address.sheet.toLowerCase() + '!' + address.reference;
      if (!Object.hasOwn(values, key)) continue;
      const value = values[key]!;
      const original = chart.workbookAst!.sheets.find(sheet => sheet.name.toLowerCase() === address.sheet.toLowerCase())
        ?.cells[address.reference]?.value;
      if (before !== (asText ? String(original) : original)) {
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
  if (Object.keys(values).some(key => !handled.has(key))) {
    throw new Error('A worksheet cell is outside the editable chart ranges');
  }
  return { series, ...(title ? { title: title[0] } : {}) };
}

export function capturePptxChartWorkbookCells(chart: ChartDrawing, series: readonly SourceValueEdit[], titleFormula?: string, title?: string) {
  if (chart.sourceWorkbook?.kind !== 'embedded') return undefined;
  const cells: Record<string, string | number> = {};
  const assigned = new Map<string, number | string>();
  const add = (formula: string | undefined, data: readonly (number | string)[], previous: readonly (number | string)[]) => {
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
      const address = sheetSeriesCell(range, offset)!.reference;
      const key = range.sheet.toLowerCase() + '!' + address;
      if (assigned.has(key) && assigned.get(key) !== value) throw new Error('PPTX chart series have conflicting values at ' + address);
      assigned.set(key, value);
      cells[key] = value;
    }
  };
  for (const change of series) {
    const previous = chart.series.find(item => item.index === change.index);
    if (!previous) continue;
    for (const key of Object.keys(sourceFields) as (keyof typeof sourceFields)[]) {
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
      } else add(previous[sourceFields[key]], data, original);
    }
  }
  if (title !== undefined && titleFormula) add(titleFormula, [title], []);
  return Object.keys(cells).length ? Object.freeze(cells) : undefined;
}

function transposeSeries(chart:ChartDrawing, series:Series[]) {
  const first=series[0]!;
  const category=sheetRange(first.categoryFormula??'');
  const count=first.categories.length;
  const appearance=chart.chartAppearance;
  if (!category?.sheet || !count || count>255 || !chart.workbookAst || !appearance?.canAddSeries ||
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
      item.sources.values?.kind!=='numRef' || !same(item.categoryFormula,first.categoryFormula!)) {
      throw new Error('Switch rows and columns requires a contiguous rectangular source in worksheet order');
    }
  }
  const n=series.length;
  const categoryFormula=vertical?formula(row-1,col+1,row-1,col+n):formula(row+1,col-1,row+n,col-1);
  const categories=Object.freeze(series.map(item=>readChartWorkbookSeries(source,item.nameFormula!,item.valueFormula!,count).name));
  const firstNew=nextIdentity(series,'index');
  return Array.from({length:count},(_,i)=>{
    const nameFormula=vertical?formula(row+i,col):formula(row,col+i);
    const valueFormula=vertical?formula(row+i,col+1,row+i,col+n):formula(row+1,col+i,row+n,col+i);
    const current=readChartWorkbookSeries(source,nameFormula,valueFormula,n);
    const values=Object.freeze(current.values);
    const index=series[i]?.index??firstNew+i-n;
    return Object.freeze({index,order:i,name:current.name,nameFormula,categoryFormula,valueFormula,categories,values,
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
    const [selected]=rows.splice(at,1);
    if (command.action==='remove') {
      if (!rows.length) throw new Error('Keep at least one chart series');
    } else {
      const destination=at+(command.action==='earlier'?-1:1);
      if (destination<0 || destination>rows.length) throw new Error('Cannot move past the last chart series');
      rows.splice(destination,0,selected!);
    }
  }
  const series=Object.freeze(transposed??rows.map((item,order)=>Object.freeze({...item,order})));
  const styles=Object.freeze(series.map(item=>{
    const style=appearance.series!.find(entry=>entry.index===item.index);
    return Object.freeze({points:Object.freeze([]),...style,index:item.index,
      indices:transposed?Object.freeze(item.values.map((_,i)=>i)):style!.indices});
  }));
  const next=Object.freeze({...appearance,series:styles,canFilterSeries:chart.graphicUri===OOXML_NAMESPACE.chart&&series.length>1,
    logScaleAllowed:canUsePptxLogScale(series,appearance.scale)});
  const edit:PptxChartSourceEdit=Object.freeze({kind:'chartSeriesOrder',slideId:command.slideId,shapeId:command.shapeId,
    indices:Object.freeze(series.map(item=>item.index)),
    ...(transposed?{bindings:Object.freeze(transposed.map(({nameFormula,categoryFormula,valueFormula,name,categories,values})=>
      Object.freeze({nameFormula,categoryFormula,valueFormula,name,categories,values})))}:{})});
  return {drawing:Object.freeze({...chart,chartAppearance:next,series}),edit};
}
