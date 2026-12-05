export type PptxChartPoint = Readonly<{ index: number; value: string }>;
export type PptxChartCache = Readonly<{
  kind: 'numCache' | 'strCache' | 'multiLvlStrCache' | 'strLit' | 'numLit';
  count?: number;
  formatCode?: string;
  levels: readonly (readonly PptxChartPoint[])[];
}>;
export type PptxChartSource = Readonly<{
  kind: 'strRef' | 'numRef' | 'multiLvlStrRef' | 'strLit' | 'numLit' | 'literal';
  formula?: string;
  cache?: PptxChartCache;
  literal?: string;
}>;
export type PptxChartSeriesSources = Readonly<Partial<Record<
  'name' | 'categories' | 'values' | 'xValues' | 'yValues' | 'bubbleSizes', PptxChartSource>>>;

type PptxChartEditTarget = Readonly<{ slideId: string; shapeId: string }>;
export type PptxChartSourceEdit = PptxChartEditTarget & (Readonly<{
  kind: 'chartSeriesSource';
  seriesIndex: number;
  formula: string;
  values: readonly number[];
}> | Readonly<{
  kind: 'insertChartSeries';
  seriesIndex: number;
  order: number;
  nameFormula: string;
  name: string;
  valueFormula: string;
  values: readonly number[];
}>);

export function withChartCache(source: PptxChartSource, values: readonly (number | string)[]): PptxChartSource {
  if (source.kind === 'literal') return Object.freeze({ ...source, literal: String(values[0] ?? '') });
  if (source.kind === 'multiLvlStrRef') return source;
  const kind = source.cache?.kind ?? (source.kind === 'strRef' ? 'strCache' : source.kind === 'numRef' ? 'numCache' : source.kind);
  const points = Object.freeze(values.map((value, index) => Object.freeze({ index, value: String(value) })));
  return Object.freeze({ ...source, cache: Object.freeze({
    kind, count: values.length,
    ...(source.cache?.formatCode === undefined && kind !== 'numCache' && kind !== 'numLit'
      ? {} : { formatCode: source.cache?.formatCode ?? 'General' }),
    levels: Object.freeze([points]),
  }) });
}
