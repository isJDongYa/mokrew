import { readChartWorkbookSeries, readChartWorkbookValues } from '@mokrew/document/drawing/chart-workbook';
import type { ChartWorkbookCellValues } from '@mokrew/document/drawing/chart-workbook';
import { stagedOfficeChartWorksheet } from '@mokrew/document/drawing/chart-creation';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import type { PptxChartSeriesSources, PptxChartSourceEdit } from '../ast/chartSources.js';
import { withChartCache } from '../ast/chartSources.js';
import { canUsePptxLogScale } from '../ast/chartAppearance.js';
import type { PptxNewChart } from '../ast/chartInsertion.js';

type Series = Readonly<{
  index: number;
  order: number;
  name: string;
  nameFormula?: string;
  categoryFormula?: string;
  valueFormula?: string;
  categories: readonly string[];
  values: readonly (number | string)[];
  bubbleSizes: readonly (number | string)[];
  sources?: PptxChartSeriesSources;
}>;
type Appearance = Readonly<{
  canAddSeries?: boolean;
  scale?: Readonly<{ min?: number; max?: number }>;
  series?: readonly Readonly<{ index: number; indices: readonly number[]; points: readonly unknown[] }>[];
}>;
type ChartDrawing = Readonly<{
  type: string;
  graphicUri?: string;
  chartType: string;
  sourceWorkbook?: Readonly<{ kind: string; partPath?: string }>;
  chartAppearance?: Appearance;
  sourceCellValues?: ChartWorkbookCellValues;
  chartSeed?: PptxNewChart;
  plots?: readonly Readonly<{ series: readonly Series[] }>[];
  series: readonly Series[];
}>;
type ChartSourceCommand = Readonly<{ slideId: string; shapeId: string; sourceRange: string }> & (
  Readonly<{ kind: 'presentation.setChartSeriesSource'; seriesIndex: number }> |
  Readonly<{ kind: 'presentation.addChartSeries'; nameRange: string }>);
type SourceValueEdit = Readonly<{
  index: number; name?: string; categories?: readonly string[]; values?: readonly number[];
}>;

const sourceFields = { name: 'nameFormula', categories: 'categoryFormula', values: 'valueFormula' } as const;
const categoryValue = new Set(['bar', 'bar-3d', 'line', 'line-3d', 'pie', 'pie-3d', 'doughnut', 'area', 'area-3d',
  'radar', 'stock', 'surface', 'surface-3d', 'of-pie']);

export function editPptxAstChartSeries(chart: ChartDrawing, command: ChartSourceCommand, entries: ReadonlyMap<string, Uint8Array>) {
  if (chart.type !== 'chart') throw new TypeError('PPTX shape is not an editable chart: ' + command.shapeId);
  const workbook = chart.sourceWorkbook;
  const bytes = workbook?.kind === 'embedded' && workbook.partPath && /\.xlsx$/iu.test(workbook.partPath)
    ? entries.get(workbook.partPath) : undefined;
  const source = bytes ?? (chart.chartSeed && stagedOfficeChartWorksheet(chart.chartSeed.series));
  if (!source) throw new Error('PPTX chart source edit requires an embedded workbook');
  if ((chart.plots?.length ?? 0) > 1 || !categoryValue.has(chart.chartType)) {
    throw new Error('PPTX chart source edit requires one category/value plot');
  }
  const formula = requiredText(command.sourceRange, 'series source range');
  const target = { slideId: command.slideId, shapeId: command.shapeId };
  if (command.kind === 'presentation.addChartSeries') {
    const first = chart.series[0];
    const categoryCount = first?.sources?.categories?.cache?.count;
    if (!chart.chartAppearance?.canAddSeries || !first || !categoryCount) {
      throw new Error('PPTX chart series insertion requires an unstacked plot with a shared local category range');
    }
    const nameFormula = requiredText(command.nameRange, 'series name cell');
    const read = readChartWorkbookSeries(source, nameFormula, formula, categoryCount, chart.sourceCellValues);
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
  const values = Object.freeze(readChartWorkbookValues(source, formula, categoryCount, chart.sourceCellValues));
  if (numbers.formula === formula && previous.values.length === values.length
    && previous.values.every((value, index) => value === values[index])) return undefined;
  const next = Object.freeze({ ...previous, valueFormula: formula, values,
    sources: Object.freeze({ ...previous.sources, values: withChartCache({ ...numbers, formula }, values) }),
  });
  const edit: PptxChartSourceEdit = Object.freeze({ ...target, kind: 'chartSeriesSource', seriesIndex, formula, values });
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
    const source = sources[key];
    if (source && value !== undefined) sources[key] = withChartCache(source, typeof value === 'string' ? [value] : value);
  }
  return Object.freeze(sources);
}

export function capturePptxChartWorkbookCells(chart: ChartDrawing, series: readonly SourceValueEdit[], titleFormula?: string, title?: string) {
  if (chart.sourceWorkbook?.kind !== 'embedded') return undefined;
  const cells = { ...chart.sourceCellValues };
  const add = (formula: string | undefined, data: readonly (number | string)[], previous: readonly (number | string)[]) => {
    const range = formula ? sheetRange(formula) : undefined;
    if (!range?.sheet) return;
    const rows = range.end.row - range.start.row;
    const columns = range.end.column - range.start.column;
    if ((rows > 0 && columns > 0) || data.length !== rows + columns + 1) return;
    for (const [offset, value] of data.entries()) {
      if (value === previous[offset]) continue;
      const address = sheetColumn(range.start.column + (columns ? offset : 0)) + (range.start.row + (rows ? offset : 0));
      cells[range.sheet.toLowerCase() + '!' + address] = value;
    }
  };
  for (const change of series) {
    const previous = chart.series.find(item => item.index === change.index);
    if (!previous) continue;
    for (const key of Object.keys(sourceFields) as (keyof typeof sourceFields)[]) {
      const value = change[key];
      if (value === undefined) continue;
      const before = previous[key];
      add(previous[sourceFields[key]], typeof value === 'string' ? [value] : value,
        typeof before === 'string' ? [before] : before);
    }
  }
  if (title !== undefined && titleFormula) add(titleFormula, [title], []);
  return Object.keys(cells).length ? Object.freeze(cells) : undefined;
}
