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
import { isList } from '@mokrew/contracts/field-values';
export const pptxSeriesColors = Object.freeze(['4279B5','D27645','408370','8A63A1','B79C46','6890A1']);
export const chartTypes = ['bar', 'line', 'pie', 'scatter', 'area', 'doughnut', 'radar', 'bubble', 'surface', 'stock'] as const;
type ChartValue = number | '';
type DataSeries = Readonly<{
  name: string; categories: readonly (string | number)[]; values: readonly ChartValue[]; bubbleSizes?: readonly ChartValue[];
}>;
type Input = Record<string, unknown>;
function inputRecord(value: unknown): value is Input {
  return !!value && typeof value === 'object' && !isList(value);
}
function inputList(value: unknown): value is readonly unknown[] {
  return isList(value);
}
const defaultBands = ['37659F','5DA3BA','84BA95','F2C45D','D77145'];

function choice<T extends string>(value: unknown, allowed: readonly T[], fallback: T): T {
  if (value === undefined) return fallback;
  const match = allowed.find(item => item === value);
  if (match === undefined) throw new TypeError('Invalid chart option. Expected one of ' + allowed.join(', '));
  return match;
}
function within(value: unknown, min: number, max: number, fallback: number): number {
  if (value === undefined) return fallback;
  if (typeof value !== 'number' || !Number.isInteger(value) || value < min || value > max) {
    throw new RangeError('Chart option out of range ' + min + '–' + max);
  }
  return value;
}
function numbers(values: unknown, count: number, field: string, blanks: boolean) {
  if (!inputList(values) || values.length !== count) throw new TypeError(field + ' must match the point count');
  return Object.freeze(Array.from(values, (value): ChartValue => {
    if (blanks && (value === null || value === '')) return '';
    if (typeof value !== 'number' || !Number.isFinite(value)) throw new TypeError('Chart ' + field + ' must be finite');
    return value;
  }));
}
function axisRange(value: unknown) {
  if (value === undefined) return {};
  if (!inputRecord(value)) throw new TypeError('Invalid numeric axis');
  const { min, max } = value;
  if (typeof min !== 'number' || typeof max !== 'number' || !Number.isFinite(min) || !Number.isFinite(max) || max <= min) {
    throw new RangeError('Chart axis requires an increasing finite range');
  }
  return { minimum: min, maximum: max };
}
function dateSerial(value: unknown) {
  if (typeof value === 'number' && Number.isInteger(value) && value >= 1 && value <= 2958465) return value;
  if (typeof value === 'string' && /^\d{4}-\d\d-\d\d$/u.test(value)) {
    const epoch = Date.parse(value + 'T00:00:00Z');
    if (Number.isFinite(epoch) && new Date(epoch).toISOString().startsWith(value)) {
      const serial = epoch / 86400000 + 25569;
      if (serial >= 2) return serial <= 60 ? serial - 1 : serial;
    }
  }
  throw new TypeError('Stock categories must be Excel date serials or ISO calendar dates');
}
export function newPptxChartSpec(command: Input, strict: boolean) {
  const { title = '', series: data } = command;
  const chartType = chartTypes.find(type => type === command.chartType);
  if (!chartType) throw new TypeError('Office chart type is unsupported: ' + command.chartType);
  if (typeof title !== 'string') throw new TypeError('Office chart title must be a string');
  if (!inputList(data) || !data.length) throw new TypeError('Office chart series must be a non-empty array');
  const xy = chartType === 'bubble' || chartType === 'scatter';
  const radial = chartType === 'doughnut' || chartType === 'pie';
  const stock = chartType === 'stock';
  const surface = chartType === 'surface';
  if (chartType === 'pie' && data.length !== 1) throw new TypeError('A pie chart requires exactly one series');
  if (surface && data.length < 2) throw new TypeError('Surface charts require at least two rows');
  if (stock && ![3,4].includes(data.length)) throw new TypeError('Stock series must be [Open,] High, Low, Close');
  if (data.length * (chartType === 'bubble' ? 3 : 2) > 16384) throw new RangeError('Office chart exceeds the worksheet width');
  let firstCategories: DataSeries['categories'] | undefined;
  const series = Object.freeze(Array.from(data, (input): DataSeries => {
    if (!inputRecord(input) || typeof input.name !== 'string') throw new TypeError('Office chart series name must be a string');
    const source = input.values ?? (xy ? input.yValues : undefined);
    if (!inputList(source) || !source.length || source.length > 1048575) throw new RangeError('Chart series values must fit worksheet rows');
    const count = source.length;
    const values = numbers(source, count, 'values', !surface && !stock);
    const raw = xy ? input.xValues ?? input.categories : input.categories;
    if (!inputList(raw) || raw.length !== count) throw new TypeError('Chart categories and values must have the same length');
    const categories = xy ? numbers(raw, count, 'xValues', true) : Object.freeze(Array.from(raw, label => {
      if (stock) return dateSerial(label);
      if (typeof label !== 'string') throw new TypeError('Chart categories must be strings');
      return label;
    }));
    if (surface && count < 2) throw new TypeError('Surface charts require at least two columns');
    if (stock && categories.some((date, i) => i > 0 && Number(date) <= Number(categories[i-1]))) {
      throw new RangeError('Stock categories must be strictly increasing');
    }
    const sizes = chartType === 'bubble' ? numbers(input.bubbleSizes, count, 'bubbleSizes', true) : undefined;
    if (sizes?.some(value => value !== '' && value < 0)) throw new RangeError('Bubble sizes cannot be negative');
    if (input.bubbleSizes !== undefined && !sizes) throw new TypeError('Only bubble charts accept bubbleSizes');
    const first = firstCategories;
    if (first && !xy && (surface || stock || chartType === 'radar' || command.grouping === 'stacked')
      && (count !== first.length || categories.some((item, i) => item !== first[i]))) {
      throw new TypeError('All series must use the same category order');
    }
    firstCategories ??= categories;
    return Object.freeze({ name: input.name, categories, values, ...(sizes ? { bubbleSizes: sizes } : {}) });
  }));
  if (stock) {
    const [highest, lowest, closing] = series.slice(-3);
    if (!highest || !lowest || !closing) throw new RangeError('Missing stock prices');
    for (const [i, value] of closing.values.entries()) {
      const close = Number(value), open = series.length === 4 ? Number(series[0]?.values[i]) : close;
      if (Number(highest.values[i]) < Math.max(open, close) || Number(lowest.values[i]) > Math.min(open, close)) {
        throw new RangeError('Invalid stock high/low range');
      }
    }
  }
  const direction = chartType === 'bar' ? choice(command.direction, ['bar','col'] as const, 'col') : undefined;
  const grouping = chartType === 'bar' ? choice(command.grouping, ['clustered','stacked','percentStacked','standard'] as const, 'clustered')
    : chartType === 'line' || chartType === 'area' ? choice(command.grouping, ['standard','stacked','percentStacked'] as const, 'standard') : undefined;
  const marker = chartType === 'line' && command.marker !== undefined
    ? choice(command.marker, ['circle','diamond','square','triangle','star','none'] as const, 'circle') : undefined;
  const bands = surface ? command.bandColors ?? defaultBands : [];
  if (!inputList(bands) || surface && (!bands.length || bands.length > 256)) throw new TypeError('Invalid surface color bands');
  const colors = Object.freeze(Array.from(bands, color => {
    if (typeof color !== 'string' || !/^#?[a-f0-9]{6}$/iu.test(color)) throw new TypeError('Invalid surface band color');
    return color.replace(/^#/u, '').toUpperCase();
  }));
  const options = Object.freeze({
    ...(grouping ? { grouping } : {}), ...(marker ? { marker } : {}),
    ...(radial ? { firstSliceAngle: within(command.firstSliceAngle, 0, 360, 0), showLabels: command.showLabels === true } : {}),
    ...(chartType === 'doughnut' ? { holeSize: within(command.holeSize, 10, 90, 50) } : {}),
    ...(chartType === 'radar' ? { radarStyle: choice(command.radarStyle, ['standard','marker','filled'] as const, 'marker') } : {}),
    ...(chartType === 'bubble' ? { bubbleScale: within(command.bubbleScale, 0, 300, 100) } : {}),
    ...(surface ? { bandColors: colors } : {}),
  });
  const axis = (type: string, id: string, crossAxisId: string, position: string, range?: unknown) =>
    Object.freeze({ type, id, crossAxisId, position, hidden: false, reversed: false, ...axisRange(range) });
  const axes = Object.freeze(radial ? [] : [
    axis(xy ? 'value' : stock ? 'date' : 'category', '100001', '100002', direction === 'bar' ? 'left' : 'bottom', xy ? command.xAxis : undefined),
    axis('value', '100002', '100001', direction === 'bar' ? 'bottom' : 'left', command.yAxis),
    ...(surface ? [axis('series', '100003', '100002', 'right')] : []),
  ]);
  return Object.freeze({ chartType, strict, title, series, options, axes, direction, xy });
}
export type PptxNewChart = ReturnType<typeof newPptxChartSpec>;
