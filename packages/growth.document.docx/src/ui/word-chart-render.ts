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
import { wordValues } from './word-values.js';
import { element } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, isList, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { renderOfficeChart as renderSlideChart } from '@mokrew/document/ui/office-chart';
import { chartDateAxis, paintChartEquationLabels, paintLinearTrendline, paintRadarChart, paintStockChart, readChartTrendlines, type ChartSeries } from '@mokrew/document/ui/office-chart-special';
import { chartDataLabelOptions, chartValueScales, paintChartDataLabels, paintFixedErrorBars } from '@mokrew/document/ui/office-chart-presentation';

const standardColors = ['#4279b5', '#d27645', '#408370', '#8a63a1', '#b79c46', '#6890a1'];
export type OfficeChartRegion = { id: string; parent?: string; kind: 'title' | 'legend' | 'plot' | 'axis' | 'series' | 'point';
  x: number; y: number; width: number; height: number; name?: string;
  sector?: { centerX: number; centerY: number; radius: number; start: number; end: number } };
export const officeChartSize = { width: 640, height: 320 };
const dataPoints = (value: unknown): unknown[] => {
  if (isList(value)) return value.map(point => typeof point === 'object' ? object(point).value ?? object(point).text : point);
  const data = object(value);
  return dataPoints(data.values ?? data.points ?? []);
};

export function renderOfficeChart(chart: Fields, theme: Fields = {}, regions?: OfficeChartRegion[]): HTMLCanvasElement {
  const canvas = element('canvas', 'office-chart');
  const { width, height } = officeChartSize;
  const appearance = object(chart.chartAppearance);
  if (chart.format === 'chartex') canvas.dataset.chartFormat = 'chartex';
  const ratio = appearance.plot ? 2 : 1;
  canvas.width = width * ratio;
  canvas.height = height * ratio;
  const title = stringValue(chart.title) || stringValue(chart.name);
  canvas.setAttribute('role', 'img');
  canvas.setAttribute('aria-label', title || 'Chart');
  const context = canvas.getContext('2d');
  if (!context) return canvas;
  context.scale(ratio,ratio);
  const plots = records(chart.plots);
  const roles = object(object(chart.stylePart).roles);
  const role = (key: string) => object(roles[key]);
  const cycle = object(chart.colorStyle).cycle;
  const palette = isList(cycle) && cycle.length ? cycle.map((color, index) =>
    stringValue(color) || itemAt(standardColors, index % standardColors.length)) : standardColors;
  const source: Fields[] = plots.length ? plots.flatMap(plot => records(plot.series).map(series => ({
    ...series, mode: plot.type, axisIds: plot.axisIds, dataLabels: chartDataLabelOptions(series, plot),
  }))) : records(chart.series);
  const blank = stringValue(chart.displayBlanksAs);
  const preserveGaps = chart.format === 'classic' && (blank === 'gap' || blank === 'span');
  const varied = wordValues(chart.pointPalette);
  const series = source.map((item,index) => {
    const points = object(item.pointColors);
    const raw = dataPoints(isList(item.yValues) && item.yValues.length ? item.yValues : item.values);
    return {
      index: typeof item.index === 'number' ? item.index : index,
      label: stringValue(item.name ?? item.title),
      labels: dataPoints(item.categories ?? item.categoryValues ?? item.xValues).map(value => String(value ?? '')),
      mode: stringValue(item.mode),
      color: stringValue(item.mode === 'line' ? item.line ?? role('dataPointLine').line : item.fill ?? role('dataPoint').fill),
      pointColor: (slot: number) => stringValue(points[slot]) || (varied.length ? stringValue(varied[slot % varied.length]) : ''),
      trendlines: readChartTrendlines(item.trendlines),
      axisIds: isList(item.axisIds) ? item.axisIds : [],
      errors: records(item.errorBars),
      dataLabels: object(item.dataLabels),
      coordinates: dataPoints(item.xValues ?? item.categories ?? item.categoryValues),
      bubbleSizes:dataPoints(item.bubbleSizes),
      missing: new Set(preserveGaps || ['bubble','scatter'].includes(stringValue(item.mode)) ? raw.flatMap((value,index) => value == null || value === '' ? [index] : []) : []),
      values: raw.map(value => {
        const amount = typeof value === 'string' ? Number(value) : numeric(value);
        return Number.isFinite(amount) ? amount : 0;
      }),
    };
  }).filter(item => item.values.length);
  context.fillStyle = '#fff';
  context.fillRect(0, 0, width, height);
  context.fillStyle = stringValue(role('title').text) || '#273443';
  context.textAlign = 'center';
  context.font = '18px sans-serif';
  context.fillText(title, width / 2, 25, width - 24);
  if (regions && title) {
    const size = Math.min(width - 20, context.measureText(title).width + 12);
    regions.push({ id: 'title', kind: 'title', name: title, x: (width - size) / 2, y: 5, width: size, height: 25 });
  }
  if (!series.length) return canvas;
  if (appearance.plot === 'column' || appearance.plot === 'line') {
    return renderSlideChart(chart,theme);
  }
  const kind = stringValue(chart.chartType ?? plots[0]?.type ?? chart.type).toLowerCase();
  const first = itemAt(series, 0);
  if (kind === 'radar') { paintRadarChart(context, width, height, series, palette); return canvas }
  if (kind === 'stock') { paintStockChart(context, width, height, chart, series); return canvas }
  if (kind.includes('pie') || kind.includes('doughnut')) {
    const total = first.values.reduce((sum, value) => sum + Math.max(0, value), 0);
    if (!total) return canvas;
    const centerX = width * .42, centerY = 172, radius = 111;
    const plotting = { x: centerX - radius, y: centerY - radius, width: radius * 2, height: radius * 2 };
    regions?.push({ id: 'plot', kind: 'plot', ...plotting }, { id: 'series:0', parent: 'plot', kind: 'series', name: first.label, ...plotting });
    let angle = -Math.PI / 2;
    for (const [index, value] of first.values.entries()) {
      const end = angle + Math.max(0, value) / total * Math.PI * 2;
      context.fillStyle = first.pointColor(index) || first.color || itemAt(palette, index % palette.length);
      context.beginPath();
      context.moveTo(centerX, centerY);
      context.arc(centerX, centerY, radius, angle, end);
      context.fill();
      if (regions && end > angle) {
        const corners = [angle, end, 0, Math.PI / 2, Math.PI, Math.PI * 1.5].filter(value => value >= angle && value <= end);
        const points = corners.map(value => [centerX + Math.cos(value) * radius, centerY + Math.sin(value) * radius]);
        points.push([centerX, centerY]);
        const x = Math.min(...points.map(point => itemAt(point, 0))), y = Math.min(...points.map(point => itemAt(point, 1)));
        regions.push({ id: 'point:0:' + index, parent: 'series:0', kind: 'point', x, y,
          width: Math.max(...points.map(point => itemAt(point, 0))) - x, height: Math.max(...points.map(point => itemAt(point, 1))) - y,
          ...optionalField('name', first.labels[index]), sector: { centerX, centerY, radius, start: angle, end } });
      }
      angle = end;
    }
    context.textAlign = 'left';
    context.font = '14px sans-serif';
    first.labels.slice(0, 12).forEach((label, index) => {
      const y = 60 + index * 19;
      context.fillStyle = first.pointColor(index) || first.color || itemAt(palette, index % palette.length);
      context.fillRect(width * .65, y - 11, 12, 12);
      context.fillStyle = '#334052';
      context.fillText(label, width * .65 + 18, y, width * .33);
    });
    if (first.labels.length) regions?.push({ id: 'legend', kind: 'legend', x: width * .65 - 4, y: 44,
      width: width * .35, height: Math.min(12, first.labels.length) * 19 });
    return canvas;
  }
  const legend = chart.seriesLegend === true && chart.legend && series.some(item => item.label);
  if (legend) canvas.setAttribute('aria-description', series.map(item => item.label).filter(Boolean).join(' · '));
  const equations = (titles: string[]) => {
    if (!titles.length) return;
    paintChartEquationLabels(context, width, titles);
    canvas.setAttribute('aria-description', [canvas.getAttribute('aria-description'), ...titles].filter(Boolean).join(' · '));
  };
  if (plots[0]?.direction === 'bar' || kind.includes('scatter') || kind==='bubble') {
    if (plots[0]?.direction === 'bar') horizontalBars(context, width, height, series, !!legend, palette);
    else equations(scatterPlot(context, width, height, series, !!legend, palette,regions));
    if (legend) plainLegend(context, width, height, series, palette);
    return canvas;
  }
  const inks = series.map((item,index) => item.color || itemAt(palette, index % palette.length));
  const legendPosition = stringValue(object(chart.legend).position) || 'bottom';
  const left = legend && legendPosition === 'left' ? 148 : 58;
  const top = legend && legendPosition === 'top' ? 69 : 45;
  const bottom = height - (legend && legendPosition === 'bottom' ? 65 : 47);
  const scales = chartValueScales(chart, series, top, bottom);
  const right = width - (legend && legendPosition === 'right' ? 115 : 23) - (scales.second ? 36 : 0);
  const count = Math.max(...series.map(item => item.values.length));
  const step = (right - left) / Math.max(1, count);
  regions?.push({ id: 'plot', kind: 'plot', x: left, y: top, width: right - left, height: bottom - top },
    { id: 'axis:value', kind: 'axis', x: left - 40, y: top - 6, width: 38, height: bottom - top + 12 },
    { id: 'axis:category', kind: 'axis', x: left, y: bottom + 4, width: right - left, height: 20 });
  if (scales.second) regions?.push({ id: 'axis:secondary', kind: 'axis', x: right + 3, y: top - 6, width: 32, height: bottom - top + 12 });
  const dates = chartDateAxis(chart, series);
  canvas.dataset.categoryAxis = dates ? 'date' : 'category';
  canvas.dataset.valueAxisBounds = [scales.first.minimum, scales.first.maximum].join(':');
  if (scales.second) canvas.dataset.secondaryAxisBounds = [scales.second.minimum, scales.second.maximum].join(':');
  const xAt = (item: ChartSeries, index: number) => {
    const time = dates?.ratio(item.labels[index]);
    return time === undefined ? left + step * (index + .5) : left + step / 2 + time * (right - left - step);
  };
  context.font = '12px sans-serif';
  for (let index = 0; index <= 4; index++) {
    const { minimum, maximum } = scales.first;
    const tick = minimum + (maximum - minimum) * index / 4;
    const y = scales.first.number(tick);
    context.strokeStyle = stringValue(role('gridlineMajor').line) || '#dbe2eb';
    context.beginPath(); context.moveTo(left, y); context.lineTo(right, y); context.stroke();
    context.fillStyle = stringValue(role('valueAxis').text) || '#5a6878'; context.textAlign = 'right';
    context.fillText(Number(tick.toPrecision(3)).toString(), left - 5, y + 4);
    if (scales.second) {
      const side = scales.second;
      const alternate = side.minimum + (side.maximum - side.minimum) * index / 4;
      context.fillStyle = '#956459';
      context.textAlign = 'left';
      context.fillText(Number(alternate.toPrecision(3)).toString(), right + 8, side.number(alternate) + 4);
    }
  }
  const dataLabels: string[] = [];
  context.save();
  context.beginPath(); context.rect(left - 2, top - 3, right - left + 4, bottom - top + 6); context.clip();
  for (const [line, item] of series.entries()) {
    const scale = scales.forSeries(item), mapY = scale.number, baseline = scale.baseline;
    const color = itemAt(inks, line);
    context.fillStyle = context.strokeStyle = color;
    const mode = plots.length > 1 ? item.mode : kind;
    const points: OfficeChartRegion[] | undefined = regions && [];
    const report = (index: number, x: number, y: number, width: number, height: number) => points?.push({
      id: 'point:' + line + ':' + index, parent: 'series:' + line, kind: 'point', ...optionalField('name', item.labels[index]),
      x, y, width, height,
    });
    if (mode.includes('line') || mode.includes('area')) {
      const segments: { x: number; y: number; index: number }[][] = [];
      let segment: typeof segments[number] | undefined;
      for (const [index,value] of item.values.entries()) {
        if (item.missing.has(index)) { if (blank === 'gap') segment = undefined; continue }
        if (!segment) { segment = []; segments.push(segment) }
        const x = xAt(item,index), y = mapY(value);
        segment.push({ x, y, index });
        if (points) report(index, x - 6, y - 6, 12, 12);
      }
      for (const points of segments) {
        const first = itemAt(points, 0), last = itemAt(points, points.length-1);
        if (mode.includes('area')) {
          context.save();
          context.globalAlpha = .35;
          context.beginPath();
          context.moveTo(first.x, mapY(baseline));
          for (const point of points) context.lineTo(point.x,point.y);
          context.lineTo(last.x, mapY(baseline));
          context.closePath();
          context.fill();
          context.restore();
        }
        context.lineWidth = 2.5;
        context.beginPath();
        context.moveTo(first.x,first.y);
        for (const point of points.slice(1)) context.lineTo(point.x,point.y);
        context.stroke();
        for (const point of points) {
          context.fillStyle = item.pointColor(point.index) || color;
          context.beginPath(); context.arc(point.x,point.y,3.5,0,Math.PI*2); context.fill();
        }
      }
    } else {
      const bar = Math.min(30, step * .76 / series.length);
      item.values.forEach((value, index) => {
        const x = xAt(item, index) + (line - series.length / 2) * bar;
        const y = Math.min(mapY(baseline), mapY(value)), height = Math.abs(mapY(value) - mapY(baseline));
        context.fillStyle = item.pointColor(index) || color;
        context.fillRect(x, y, bar, height);
        if (points && height > 0) report(index, x, y, bar, height);
      });
    }
    if (regions && points?.length) {
      let x = width, y = height, right = 0, bottom = 0;
      for (const point of points) {
        x = Math.min(x, point.x);
        y = Math.min(y, point.y);
        right = Math.max(right, point.x + point.width);
        bottom = Math.max(bottom, point.y + point.height);
        regions.push(point);
      }
      regions.push({ id: 'series:' + line, parent: 'plot', kind: 'series', name: item.label, x, y,
        width: right - x, height: bottom - y });
    }
    const shift = mode.includes('line') || mode.includes('area') ? 0 : (line - (series.length - 1) / 2) * Math.min(30, step * .76 / series.length);
    const x = (index: number) => xAt(item, index) + shift;
    paintFixedErrorBars(context, item, x, scale);
    dataLabels.push(...paintChartDataLabels(context, item, x, scale, top, value => dates?.label(value) || value,
      stringValue(role('dataLabel').text) || undefined));
  }
  context.restore();
  context.fillStyle = stringValue(role('categoryAxis').text) || '#5a6878';
  context.textAlign = 'center';
  for (const [index, label] of first.labels.entries()) if (step >= 14 || index % Math.ceil(50 / step) === 0) {
    context.fillText(dates?.label(label) || label, xAt(first, index), bottom + 17, Math.max(25, step - 3));
  }
  if (legend) plainLegend(context, width, height, series, inks, legendPosition, regions);
  if (dataLabels.length) canvas.setAttribute('aria-description', [canvas.getAttribute('aria-description'), ...dataLabels].filter(Boolean).join(' · '));
  equations(series.flatMap(item => paintLinearTrendline(context, item, index => index + 1, index => xAt(item, index), scales.forSeries(item).number)));
  return canvas;
}

function plainLegend(context: CanvasRenderingContext2D, width: number, height: number, series: ChartSeries[], palette: string[], position = 'bottom',
  regions?: OfficeChartRegion[]) {
  const items = series.slice(0, 6), left = 58, slot = (width - 81) / items.length;
  context.textAlign = 'left';
  context.font = '12px sans-serif';
  const side = position === 'right' || position === 'left';
  if (items.length) regions?.push({ id: 'legend', kind: 'legend', x: (position === 'left' ? 14 : position === 'right' ? width - 104 : left) - 4,
    y: (position === 'top' ? 40 : side ? 50 : height - 21) - 4,
    width: side ? 104 : width - 81 + 8, height: side ? items.length * 18 : 19 });
  for (const [index, item] of items.entries()) {
    const x = position === 'left' ? 14 : position === 'right' ? width - 104 : left + slot * index;
    const y = position === 'top' ? 40 : side ? 50 + index * 18 : height - 21;
    context.fillStyle = itemAt(palette, index % palette.length);
    context.fillRect(x, y, 11, 11);
    context.fillStyle = '#334052';
    context.fillText(item.label, x + 16, y + 9, side ? 84 : slot - 20);
  }
}

function horizontalBars(context: CanvasRenderingContext2D, width: number, height: number, series: ChartSeries[], legend: boolean, palette: string[]): void {
  const left = 110, right = width - 25, top = 46, bottom = height - (legend ? 65 : 43);
  const values = series.flatMap(series => series.values);
  const max = Math.max(1, ...values), min = Math.min(0, ...values);
  const x = (value: number) => left + (value - min) / (max - min) * (right - left);
  const count = Math.max(...series.map(item => item.values.length));
  const band = (bottom - top) / count, bar = Math.min(26, band * .82 / series.length);
  context.font = '12px sans-serif';
  context.textAlign = 'center';
  for (let tick = 0; tick < 5; tick++) {
    const value = min + (max - min) * tick / 4;
    plotGridLine(context, x(value), top, x(value), bottom);
    context.fillStyle = '#5a6878';
    context.fillText(String(Number(value.toPrecision(3))), x(value), bottom + 16);
  }
  for (const [number, item] of series.entries()) {
    context.fillStyle = itemAt(palette, number % palette.length);
    item.values.forEach((value, index) => context.fillRect(Math.min(x(0), x(value)),
      top + band * (index + .5) + (number - series.length / 2) * bar, Math.abs(x(value) - x(0)), bar));
  }
  context.fillStyle = '#5a6878';
  context.textAlign = 'right';
  series[0]?.labels.forEach((title, index) => context.fillText(title, left - 7, top + band * (index + .5) + 4, left - 14));
}

function scatterPlot(context: CanvasRenderingContext2D, width: number, height: number,
    series: Array<ChartSeries & {bubbleSizes:unknown[];missing:Set<number>}>, legend: boolean,
    palette: string[], regions?:OfficeChartRegion[]) {
  const left = 58, top = 45, bottom = height - (legend ? 65 : 47), right = width - 23;
  const points = series.map(item => item.values.flatMap((value,index) => {
    const input = item.coordinates[index];
    if (item.missing.has(index)||typeof input !== 'number' && (typeof input !== 'string' || !input.trim())) return [];
    const size=item.mode==='bubble'?Number(item.bubbleSizes[index]):1;
    const x = Number(input);
    return Number.isFinite(x)&&Number.isFinite(size)&&size>0 ? [{ x,y:value,index,size }] : [];
  }));
  const coordinates = points.flat();
  if (!coordinates.length) return [];
  const bubble=series.some(item=>item.mode==='bubble'),padding=bubble?19:0;
  const bounds = (key:'x'|'y'|'size') => {
    let min=Infinity,max=-Infinity;
    for(const p of coordinates){min=Math.min(min,p[key]);max=Math.max(max,p[key])}
    return {min:min===max?min-.5:min,max,span:max-min||1};
  };
  const x=bounds('x'),y=bounds('y'),maximum=bounds('size').max;
  const projectX=(value:number)=>left+padding+(value-x.min)/x.span*(right-left-padding*2);
  const projectY=(value:number)=>bottom-padding-(value-y.min)/y.span*(bottom-top-padding*2);
  const plotting={x:left,y:top,width:right-left,height:bottom-top};
  regions?.push({id:'plot',kind:'plot',...plotting});
  context.font = '12px sans-serif';
  for (let tick = 0; tick < 5; tick++) {
    const xValue = x.min + x.span * tick / 4, yValue = y.min + y.span * tick / 4;
    plotGridLine(context, projectX(xValue), top, projectX(xValue), bottom);
    plotGridLine(context, left, projectY(yValue), right, projectY(yValue));
    context.fillStyle = '#5a6878';
    context.textAlign = 'center';
    context.fillText(String(Number(xValue.toPrecision(3))), projectX(xValue), bottom + 16);
    context.textAlign = 'right';
    context.fillText(String(Number(yValue.toPrecision(3))), left - 5, projectY(yValue) + 4);
  }
  for (const [index, item] of points.entries()) {
    const row=itemAt(series, index),name='series:'+index;
    regions?.push({id:name,parent:'plot',kind:'series',name:row.label,...plotting});
    context.fillStyle=itemAt(palette, index % palette.length);
    for (const point of item) {
      const cx=projectX(point.x),cy=projectY(point.y);
      const radius=bubble?Math.max(1.5,18*Math.sqrt(point.size/maximum)):4.5;
      context.beginPath();
      context.arc(cx,cy,radius,0,Math.PI*2);
      if(bubble){context.save();context.globalAlpha=.72;context.fill();context.restore();context.strokeStyle=context.fillStyle;context.stroke()}
      else context.fill();
      regions?.push({id:'point:'+index+':'+point.index,kind:'point',parent:name,name:point.x+', '+point.y,
        x:cx-radius,y:cy-radius,width:radius*2,height:radius*2,
        sector:{centerX:cx,centerY:cy,radius,start:0,end:Math.PI*2}});
    }
  }
  return series.flatMap(item => {
    const number = (index: number) => Number(item.coordinates[index]);
    return paintLinearTrendline(context, item, number, index => projectX(number(index)), projectY);
  });
}

function plotGridLine(context: CanvasRenderingContext2D, x: number, y: number, endX: number, endY: number) {
  context.strokeStyle = '#dbe2eb';
  context.beginPath();
  context.moveTo(x, y);
  context.lineTo(endX, endY);
  context.stroke();
}
