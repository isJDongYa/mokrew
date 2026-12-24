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
import { itemAt, object, records, stringValue } from '@mokrew/contracts/field-values';
import { chartPoint } from './office-chart-hit.js';
import type { ChartHitList } from './office-chart-hit.js';

type Fields = Record<string, unknown>;
type Trendline = { type: string; displayEquation: boolean; equationLabel?: string; intercept?: number };
export type ChartSeries = { lineColor?:string;fillColor?:string; pointColor?:(i:number)=>string; index: number; label: string; labels: string[]; values: number[]; coordinates: unknown[]; mode?: string;
  trendlines: Trendline[]; axisIds: unknown[]; errors: Fields[]; dataLabels: Fields };

export function readChartTrendlines(value: unknown): Trendline[] {
  return records(value).map(line => ({ type: stringValue(line.type), displayEquation: line.displayEquation === true,
    equationLabel: stringValue(line.equationLabel), ...(typeof line.intercept === 'number' ? { intercept: line.intercept } : {}) }));
}

export function paintLinearTrendline(context: CanvasRenderingContext2D, series: ChartSeries, number: (index: number) => number,
  horizontal: (index: number) => number, vertical: (value: number) => number): string[] {
  if (!series.trendlines.length) return [];
  const points = series.values.flatMap((y, index) => {
    const x = number(index);
    return Number.isFinite(x) && Number.isFinite(y) ? [{ x, y, index }] : [];
  });
  if (points.length < 2) return [];
  const meanX = points.reduce((sum, point) => sum + point.x, 0) / points.length;
  const meanY = points.reduce((sum, point) => sum + point.y, 0) / points.length;
  const labels: string[] = [];
  for (const trend of series.trendlines) {
    if (trend.type !== 'linear') {
      if (trend.displayEquation && trend.equationLabel) labels.push(trend.equationLabel);
      continue;
    }
    const fixed = trend.intercept;
    let sum = 0, squared = 0, minimum = itemAt(points, 0), maximum = minimum;
    for (const point of points) {
      const x = fixed === undefined ? point.x - meanX : point.x;
      sum += x * (point.y - (fixed ?? meanY));
      squared += x * x;
      if (point.x < minimum.x) minimum = point;
      if (point.x > maximum.x) maximum = point;
    }
    if (!squared) continue;
    const slope = sum / squared, intercept = fixed ?? meanY - slope * meanX;
    context.save();
    context.strokeStyle = '#865363';
    context.lineWidth = 1.5;
    context.setLineDash([6, 4]);
    context.beginPath();
    context.moveTo(horizontal(minimum.index), vertical(slope * minimum.x + intercept));
    context.lineTo(horizontal(maximum.index), vertical(slope * maximum.x + intercept));
    context.stroke();
    context.restore();
    const format = (value: number) => Number(Math.abs(value) < 1e-9 ? 0 : value.toPrecision(5));
    if (trend.displayEquation) labels.push(trend.equationLabel || 'y = ' + format(slope) + 'x'
      + (intercept < -1e-9 ? ' − ' : ' + ') + format(Math.abs(intercept)));
  }
  return labels;
}

export function paintChartEquationLabels(context: CanvasRenderingContext2D, width: number, labels: string[]) {
  context.fillStyle = '#693945';
  context.textAlign = 'right';
  context.font = '13px sans-serif';
  for (const [index, label] of labels.slice(0, 5).entries()) context.fillText(label, width - 35, 54 + 17 * index, width / 2);
}

export function chartDateAxis(chart: Fields, series: ChartSeries[]) {
  const axis = records(chart.axes).find(axis => axis.type === 'date');
  if (!axis) return;
  const system1904 = chart.workbookDateSystem === '1904';
  const serial = (value: unknown) => {
    if (typeof value !== 'number' && (typeof value !== 'string' || !value.trim())) return;
    const number = Number(value);
    if (Number.isFinite(number)) return number;
    if (typeof value !== 'string') return;
    const time = Date.parse(value);
    if (!Number.isFinite(time)) return;
    const epoch = system1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, time < Date.UTC(1900, 2, 1) ? 31 : 30);
    return (time - epoch) / 86_400_000;
  };
  const days = series.flatMap(item => item.labels.flatMap(value => serial(value) ?? []));
  if (days.length < 2) return;
  let min = itemAt(days, 0), max = min;
  for (const value of days) { min = Math.min(min, value); max = Math.max(max, value) }
  if (max === min) return;
  const numberFormat = stringValue(axis.numberFormat);
  function dateLabel(value: unknown) {
    const day = serial(value);
    if (day === undefined) return '';
    if (!system1904 && day === 60) return numberFormat === 'yyyy-mm' ? '1900-02' : '1900-02-29';
    const offset = system1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, day < 60 ? 31 : 30);
    const date = new Date(offset + day * 86_400_000);
    if (!Number.isFinite(date.getTime())) return '';
    const iso = date.toISOString();
    return numberFormat === 'yyyy-mm' ? iso.slice(0, 7) : iso.slice(0, 10);
  }
  return { ratio(value: unknown) { const day = serial(value); return day === undefined ? undefined : (day - min) / (max - min) }, label: dateLabel };
}

export function paintRadarChart(context: CanvasRenderingContext2D, width: number, height: number, series: ChartSeries[],
  palette: string[],hits?:ChartHitList) {
  const first = series[0];
  if (!first || first.values.length < 3) return;
  const count = first.values.length;
  const labels = first.labels;
  const centerX = width / 2, centerY = (height + 24) / 2, radius = Math.min(width * .3, height * .35);
  hits?.push({kind:'plot',box:[centerX-radius,centerY-radius,radius*2,radius*2]},
    {kind:'axis',box:[centerX-radius-20,centerY-radius-24,radius*2+40,radius*2+48],label:'category',
      contains:(x,y)=>Math.hypot(x-centerX,y-centerY)>radius && Math.hypot(x-centerX,y-centerY)<=radius+26});
  const max = Math.max(1, ...series.flatMap(item => item.values));
  const point = (index: number, fraction: number) => {
    const angle = index / count * 2 * Math.PI - Math.PI / 2;
    return [centerX + Math.cos(angle) * radius * fraction, centerY + Math.sin(angle) * radius * fraction] as const;
  };
  function polygon(points: readonly (readonly [number, number])[]) {
    context.beginPath();
    for (const [x, y] of points) context.lineTo(x, y);
    context.closePath();
    context.stroke();
  }
  context.strokeStyle = '#dbe2eb';
  for (const scale of [.25, .5, .75, 1]) polygon(Array.from({length: count}, (_, index) => point(index, scale)));
  context.font = '12px sans-serif';
  context.textAlign = 'center'; context.textBaseline = 'middle';
  context.fillStyle = '#5a6878';
  for (let index = 0; index < count; index++) {
    const [x,y] = point(index, 1);
    context.beginPath(); context.moveTo(centerX, centerY); context.lineTo(x, y); context.stroke();
    context.fillText(labels[index] ?? '', ...point(index, 1.17), 100);
  }
  context.lineWidth = 2;
  for (const [index, item] of series.entries()) {
    const points = item.values.map((value, index) => point(index, Math.max(0, value) / max));
    context.strokeStyle = context.fillStyle = itemAt(palette, index % palette.length);
    polygon(points);
    for (const [number,[x,y]] of points.entries()) {
      context.beginPath(); context.arc(x,y,3.5,0,2*Math.PI); context.fill();
      chartPoint(hits,item.index,number,item.labels[number],x-5,y-5,10,10);
    }
  }
}

export function paintStockChart(context: CanvasRenderingContext2D, width: number, height: number, chart: Fields,
  series: ChartSeries[],hits?:ChartHitList) {
  if (series.length < 3) return;
  const high = itemAt(series, series.length - 3), low = itemAt(series, series.length - 2), close = itemAt(series, series.length - 1);
  const left = 58, right = width - 29, top = 51, bottom = height - 44;
  hits?.push({kind:'plot',box:[left,top,right-left,bottom-top]},
    {kind:'axis',box:[0,top,left,bottom-top],label:'value'},
    {kind:'axis',box:[left,bottom,right-left,27],label:'category'});
  const dates = chartDateAxis(chart, series);
  const length = Math.min(high.values.length, low.values.length, close.values.length);
  const min = Math.min(...low.values), max = Math.max(...high.values);
  const y = (value: number) => bottom - (value - min) / Math.max(1, max - min) * (bottom - top);
  context.font = '12px sans-serif';
  for (let index = 0; index < 5; index++) {
    const value = min + (max - min) * index / 4;
    context.strokeStyle = '#dbe2eb';
    context.beginPath(); context.moveTo(left, y(value)); context.lineTo(right, y(value)); context.stroke();
    context.textAlign = 'right'; context.fillStyle = '#5a6878';
    context.fillText(String(Number(value.toPrecision(4))), left - 6, y(value) + 4);
  }
  context.strokeStyle = '#4279b5'; context.lineWidth = 2;
  for (let index = 0; index < length; index++) {
    const label = high.labels[index];
    const x = left + 20 + (right - left - 40) * (dates?.ratio(label) ?? (index + .5) / length);
    const closeAt = y(itemAt(close.values, index));
    context.beginPath(); context.moveTo(x, y(itemAt(high.values, index))); context.lineTo(x, y(itemAt(low.values, index)));
    context.moveTo(x, closeAt); context.lineTo(x + 9, closeAt); context.stroke();
    chartPoint(hits,high.index,index,label,x-4,y(itemAt(high.values, index))-4,8,8);
    chartPoint(hits,low.index,index,label,x-4,y(itemAt(low.values, index))-4,8,8);
    chartPoint(hits,close.index,index,label,x,closeAt-4,10,8);
    context.fillStyle = '#5a6878'; context.textAlign = 'center';
    context.fillText(dates?.label(label) || label || '', x, bottom + 17, 100);
  }
  const legend = object(chart.legend);
  if (chart.seriesLegend !== true || !Object.keys(legend).length) return;
  context.fillStyle = '#334052'; context.textAlign = 'left';
  context.fillText(series.map(item => item.label).filter(Boolean).join(' · '), left, height - 8, width - left - 20);
  hits?.push({kind:'legend',box:[left-3,height-22,width-left-20,20]});
}
