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
  autoCat?:boolean;
  references?:Readonly<{formula?:string;full?:string;level?:string}>;
  cache?: PptxChartCache;
  literal?: string;
}>;
export type PptxChartSeriesSources = Readonly<Partial<Record<
  'name' | 'categories' | 'values' | 'xValues' | 'yValues' | 'bubbleSizes', PptxChartSource>>>;

type PptxChartEditTarget = Readonly<{ slideId: string; shapeId: string }>;
export type PptxChartSourceEdit = PptxChartEditTarget & (Readonly<{
  kind: 'chartSeriesOrder';
  indices: readonly number[];
  bindings?: readonly Readonly<{ nameFormula: string; categoryFormula: string; valueFormula: string;
    name: string; categories: readonly string[]; values: readonly number[] }>[];
}> | Readonly<{
  kind: 'chartSeriesSource';
  pointIndices?: readonly number[];
  seriesIndex: number;
  formula: string;
  categoryFormula?: string;
  categories?: readonly string[];
  references?:PptxChartSource['references'];
  values: readonly (number|'')[];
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
  const numeric = kind === 'numCache' || kind === 'numLit';
  const before = source.cache?.levels[0];
  const points: PptxChartPoint[] = [];
  for (let index = 0; index < values.length; index++) {
    if (!(index in values) || (numeric && values[index] === '')) continue;
    const value = String(values[index]);
    // Missing points and noncanonical numbers may have equal projected
    // values. Reuse a point only at the exact native index and spelling.
    const point = before?.[points.length];
    points.push(point?.index === index && point.value === value && Object.isFrozen(point)
      ? point : Object.freeze({ index, value }));
  }
  return Object.freeze({ ...source, cache: Object.freeze({
    kind, count: values.length,
    ...(source.cache?.formatCode === undefined && kind !== 'numCache' && kind !== 'numLit'
      ? {} : { formatCode: source.cache?.formatCode ?? 'General' }),
    levels: Object.freeze([Object.freeze(points)]),
  }) });
}

type PptxLabelRange = Readonly<{ formula:string; points?:readonly PptxChartPoint[] }>;
export type PptxChartLabels = Readonly<{
  fields?: readonly (PptxLabelRange & { id:string })[];
  forSave?:boolean; showRange?:boolean; geometry?:string;
  layout?:Readonly<{x?:string;y?:string;width?:string;height?:string}>;
  showLeaderLines?:boolean; leaderLineWidth?:string; text?:string;
}>;
export type PptxChartLabelExtensions = Readonly<{
  range?:PptxLabelRange; group?:PptxChartLabels;
  points?:readonly (PptxChartLabels & { index:number })[];
}>;
