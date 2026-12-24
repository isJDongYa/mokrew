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
export { pptxSeriesColors, chartTypes, newPptxChartSpec, type PptxNewChart } from './pptx-chart-specification.js';
import { isObject, isList, numbers, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

export const pptxChartTypes = ['bar','horizontal','line','radar','stock','area','combo','pie','scatter','bubble'] as const;
export type PptxChartType = typeof pptxChartTypes[number];
export type ChartTypeRestriction = 'source' | 'hidden' | 'categories' | 'features' | 'stock' | 'combo' | 'radar' | 'pie' | 'scatter' | 'bubble';

export function pptxChartType(chart: Fields): string {
  const plots = records(chart.plots);
  if (plots.length) return plots.length === 2 && plots[0]?.type === 'bar' && plots[1]?.type === 'line' ? 'combo' : '';
  if (chart.chartType === 'bar' && chart.direction === 'bar') return 'horizontal';
  return stringValue(chart.chartType);
}

// The editor and preview both decide from the presentation AST. A change of
// plot family must not silently drop series or guess which column contains X.
export function pptxChartRestriction(chart: Fields, target: PptxChartType): ChartTypeRestriction | undefined {
  const appearance = object(chart.chartAppearance);
  if (isList(appearance.hiddenSeries) && appearance.hiddenSeries.length) return 'hidden';
  if (!appearance.plot || !chart.canChangeChartType) return 'source';
  if (target === 'bar' || target === 'line') return;
  const series = records(chart.series);
  const raw = series[0]?.categories;
  const categories: readonly unknown[] = isList(raw) ? raw : [];
  if (!categories.length || series.some(s => !isList(s.values)
    || s.values.length !== categories.length || !isList(s.categories)
    || s.categories.length !== categories.length || s.categories.some((x,i) => x !== categories[i]))) return 'categories';
  const axes = records(chart.axes);
  if (axes.length !== 2 || !axes.some(axis => axis.type === 'category' || axis.type === 'date')
    || !axes.some(axis => axis.type === 'value') || !isList(chart.plotAxisIds) || chart.plotAxisIds.length !== 2) return 'source';
  if (appearance.labels || appearance.dataTable || appearance.hiddenDataTable
    || records(appearance.series).some(item => item.trend || item.complexTrend || item.errors
      || item.complexErrors || item.labels || item.marker || item.pointMarkers || item.pointColors || item.pointPaints)) return 'features';
  if (target === 'combo' && series.length < 2) return 'combo';
  if (target === 'radar' && categories.length < 3) return 'radar';
  if (target === 'pie' && (series.length !== 1 || !numbers(series[0]?.values)
    || series[0].values.some(v => v < 0) || !series[0].values.some(v => v > 0))) return 'pie';
  if (target === 'stock' || target === 'scatter' || target === 'bubble') {
    if (categories.some(value => !String(value).trim() || !Number.isFinite(Number(value)))) return target;
    const columns: number[][] = [];
    for (const s of series) {
      if (!numbers(s.values) || !['numRef','numLit'].includes(stringValue(object(object(s.sources).categories).kind))) return target;
      columns.push(s.values);
    }
    if (target === 'stock') {
      const [high,low,close] = columns;
      if (columns.length !== 3 || !high || !low || !close) return 'stock';
      for (const [i,price] of close.entries()) {
        const upper = high[i], lower = low[i];
        if (upper === undefined || lower === undefined || upper < price || lower > price) return 'stock';
      }
    }
    const sizes = columns[1];
    if (target === 'bubble' && (columns.length !== 2 || !sizes
      || sizes.some(v => v < 0) || !sizes.some(v => v > 0))) return 'bubble';
  }
  return undefined;
}

// Keep workbook ownership, expressions, cache records, axis identifiers and
// stable series IDs as authored. The compiler only changes their chart roles.
export function pptxChartPreview(chart: Fields, target: PptxChartType): Fields {
  if (target === pptxChartType(chart)) return chart;
  const { axes, plotAxisIds, chartAppearance, ...rest } = chart;
  if (target === 'bar' || target === 'line') return { ...chart, chartType: target,
    chartAppearance: { ...object(chartAppearance), plot: target === 'bar' ? 'column' : 'line' },
    plotOptions:{grouping: target === 'bar' ? 'clustered' : 'standard'} };
  const series = records(chart.series);
  const paints: Record<string, Fields> = {};
  for (const style of records(object(chartAppearance).series)) {
    if (target === 'bubble' && style.index !== series[0]?.index) continue;
    const paint = isObject(style.fillPaint) ? style.fillPaint
      : typeof style.fillColor === 'string' && style.fillColor ? Object.freeze({color:style.fillColor}) : undefined;
    if (paint) paints[String(style.index)] = paint;
  }
  const base = { ...rest, chartType:target, chartAppearance:undefined, canChangeChartType:false, plotOptions:Object.freeze({}),
    ...(Object.keys(paints).length ? { seriesPaints:Object.freeze(paints) } : {}) };
  if (target === 'pie') return { ...base, axes:undefined, plotAxisIds:undefined, plotOptions:Object.freeze({ showLabels:false }) };
  if (target === 'combo') {
    const columns = Object.freeze(series.slice(0,1));
    return { ...base, axes, plotAxisIds:undefined, chartType:'bar', editableData:false, series:columns, plotOptions:Object.freeze({grouping:'clustered'}),
      plots:Object.freeze([Object.freeze({type:'bar', axisIds:plotAxisIds, series:columns}),
        Object.freeze({type:'line', axisIds:plotAxisIds, series:Object.freeze(series.slice(1))})]) };
  }
  const result = { ...base, axes, plotAxisIds };
  if (target === 'horizontal') return { ...result, chartType:'bar', direction:'bar',
    plotOptions:Object.freeze({ grouping:'clustered' }), axes:Object.freeze(records(axes).map(axis =>
      Object.freeze({ ...axis, position:axis.type === 'value' ? 'bottom' : 'left' }))) };
  if (target === 'area') return { ...result, plotOptions:Object.freeze({ grouping:'standard' }) };
  if (target === 'radar') return { ...result, plotOptions:Object.freeze({ radarStyle:'standard' }) };
  if (target === 'scatter' || target === 'bubble') {
    const sizes = target === 'bubble' ? series[1] : undefined;
    const points = (sizes ? series.slice(0,1) : series).map(s => {
      const { categories, values, ...sources } = object(s.sources);
      if (!isList(s.categories)) throw new TypeError('Missing chart categories');
      return Object.freeze({ ...s, xValues:Object.freeze(s.categories.map(Number)),
        ...(sizes ? { bubbleSizes:sizes.values, ...(sizes.valueFormula ? { bubbleFormula:sizes.valueFormula } : {}) } : {}),
        sources:Object.freeze({ ...sources, xValues:categories, yValues:values,
          ...(sizes ? { bubbleSizes:object(sizes.sources).values } : {}) }) });
    });
    return { ...result, series:Object.freeze(points),
      axes:Object.freeze(records(axes).map(axis => axis.type === 'value' ? axis : Object.freeze({ ...axis, type:'value' }))) };
  }
  return result;
}
