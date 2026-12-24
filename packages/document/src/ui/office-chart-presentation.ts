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
import { object, records, stringValue } from '@mokrew/contracts/field-values';
import type { ChartSeries } from './office-chart-special.js';
import { sheetChartScale } from './sheet-chart-scale.js';

type Fields = Record<string, unknown>;
type Scale = { minimum: number; maximum: number; reversed: boolean; number: (value: number) => number; baseline: number;
  logarithmicBase?: number | undefined; tick?: (portion: number) => number };

export function chartValueScales(chart: Fields, series: ChartSeries[], top: number, bottom: number) {
  const axes = records(chart.axes).filter(item => item.type === 'value' && (chart.workbookDateSystem !== undefined || item.hidden !== true));
  const primary = axes.find(item => item.position === 'left') ?? axes.find(item => item.position !== 'right');
  const secondary = axes.find(item => item.position === 'right' && series.some(series => series.axisIds.includes(item.id)));
  const onSecondary = (item: ChartSeries) => Boolean(secondary && item.axisIds.includes(secondary.id));
  function scale(axis: Fields | undefined, inputs: ChartSeries[]): Scale {
    let lower = 0, upper = 1;
    for (const item of inputs) {
      const [minus, plus] = errorDeviation(item.errors);
      for (const value of item.values) {
        lower = Math.min(lower, value - minus);
        upper = Math.max(upper, value + plus);
      }
    }
    if (chart.workbookDateSystem !== undefined) {
      const custom = sheetChartScale(axis, axis?.logarithmicBase ? inputs.flatMap(s => s.values) : [], bottom, top, lower, upper);
      if (custom) return custom;
    }
    const minimum = typeof axis?.minimum === 'number' ? axis.minimum : lower;
    const maximum = typeof axis?.maximum === 'number' ? axis.maximum : upper;
    const range = maximum - minimum > 0 ? maximum - minimum : 1;
    const reversed = axis?.reversed === true;
    return { minimum, maximum: minimum + range, reversed,
      number: value => reversed ? top + (value - minimum) / range * (bottom - top) : bottom - (value - minimum) / range * (bottom - top),
      baseline: Math.max(minimum, Math.min(maximum, 0)),
    };
  }
  const first = scale(primary, series.filter(item => !onSecondary(item)));
  const second = secondary && scale(secondary, series.filter(onSecondary));
  return { first, second: secondary?.hidden ? undefined : second, forSeries: (item: ChartSeries) => onSecondary(item) && second ? second : first };
}

function errorDeviation(source: Fields[]) {
  let minus = 0, plus = 0;
  for (const error of source) {
    if (error.type !== 'fixedVal' || error.direction !== 'y' || typeof error.amount !== 'number' || error.amount <= 0) continue;
    if (error.sign === 'both' || error.sign === 'minus') minus = Math.max(minus, error.amount);
    if (error.sign === 'both' || error.sign === 'plus') plus = Math.max(plus, error.amount);
  }
  return [minus, plus] as const;
}

export function paintFixedErrorBars(context: CanvasRenderingContext2D, series: ChartSeries, xAt: (index: number) => number, scale: Scale) {
  if (!series.errors.length) return;
  const errors = series.errors.filter(error => error.type === 'fixedVal' && error.direction === 'y' && typeof error.amount === 'number');
  context.strokeStyle = '#6b5260';
  context.lineWidth = 1;
  for (const [index, value] of series.values.entries()) {
    if (scale.logarithmicBase && value <= 0) continue;
    const x = xAt(index);
    for (const error of errors) {
      const [minus, plus] = errorDeviation([error]);
      const start = scale.number(value + plus), end = scale.number(value - minus);
      context.beginPath();
      context.moveTo(x, start);
      context.lineTo(x, end);
      if (error.endCaps === true) {
        context.moveTo(x - 4, start); context.lineTo(x + 4, start);
        context.moveTo(x - 4, end); context.lineTo(x + 4, end);
      }
      context.stroke();
    }
  }
}

export function chartDataLabelOptions(series: Fields, plot: Fields) {
  return { ...object(plot.dataLabels), ...object(series.dataLabels) };
}

export function paintChartDataLabels(context: CanvasRenderingContext2D, series: ChartSeries, xAt: (index: number) => number,
  scale: Scale, top: number, formatCategory: (value: string | undefined) => string | undefined, color = '#253549') {
  const labels = series.dataLabels;
  const overrides = new Map(records(labels.points).map(point => [point.index, point]));
  if (labels.hidden || !overrides.size && !labels.showValue && !labels.showCategory && !labels.showSeries) return [];
  context.fillStyle = color;
  context.font = '12px sans-serif';
  const results: string[] = [];
  for (const [index, value] of series.values.entries()) {
    if (scale.logarithmicBase && value <= 0) continue;
    const point = overrides.get(index);
    if (point?.hidden) continue;
    const position = stringValue(point?.position ?? labels.position);
    const elements = [labels.showCategory && formatCategory(series.labels[index]), labels.showSeries && series.label,
      labels.showValue && String(Number(value.toPrecision(6)))].filter(Boolean);
    const text = stringValue(object(point?.textSource).value) || elements.join(stringValue(labels.separator) || ' · ');
    if (!text) continue;
    const x = xAt(index), y = scale.number(value);
    const center = (y + scale.number(scale.baseline)) / 2;
    context.textAlign = position === 'l' ? 'right' : position === 'r' ? 'left' : 'center';
    const left = x + (position === 'l' ? -8 : position === 'r' ? 8 : 0);
    const line = position === 'ctr' ? center + 4 : position === 'inBase' ? scale.number(scale.baseline) + (value >= scale.baseline ? -5 : 13)
      : position === 'inEnd' || position === 'b' ? y + 14 : y - 7;
    context.fillText(text, left, Math.max(top + 10, line), 125);
    if (results.length < 12) results.push(text);
  }
  return results;
}
