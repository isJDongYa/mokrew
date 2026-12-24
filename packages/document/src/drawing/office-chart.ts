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
import type { ChartCanvas } from './slide-chart-scene.js';
import { optionalField, itemAt, isList, numeric, object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { paintPptxChartFamily } from './pptx-chart-families.js';
import { paintPptxChart } from './pptx-chart-rendering.js';
import { chartDateAxis, paintChartEquationLabels, paintLinearTrendline, paintRadarChart, paintStockChart, readChartTrendlines } from './office-chart-special.js';
import type { ChartSeries } from './office-chart-special.js';
import { chartDataLabelOptions, chartValueScales, paintChartDataLabels, paintFixedErrorBars } from './office-chart-presentation.js';
import { addChartSeriesRegion, chartBoxUnion, chartSize, chartTextAtLayout } from './slide-chart-scene.js';
import type { ChartBox, ChartRegion, ChartScene } from './slide-chart-scene.js';

const standardColors = ['#4279b5', '#d27645', '#408370', '#8a63a1', '#b79c46', '#6890a1'];
const dataPoints = (value: unknown): unknown[] => {
  if (isList(value)) return value.map(point => typeof point === 'object' ? object(point).value ?? object(point).text : point);
  const data = object(value);
  return dataPoints(data.values ?? data.points ?? []);
};

// Canvas coordinates and hit targets share one 640 x 320 chart scene.
// Device, viewport and group scaling are owned by the caller.
export function paintOfficeChart(context: ChartCanvas, chart: Fields, theme: Fields = {}, scene?: ChartScene) {
  const result: { dataset: Record<string, string>; description: string } = { dataset: {}, description: '' };
  const { width, height } = chartSize;
  const appearance = object(chart.chartAppearance);
  if (scene) {
    scene.length = 0;
    scene.push({ target: { kind: 'area' }, box: { x: 0, y: 0, width, height } });
  }
  const title = stringValue(chart.title) || (appearance.titlePresent === false ? '' : stringValue(chart.name));
  const plots = records(chart.plots);
  const customColors = records(object(chart.colorStyle).colors).flatMap(color => {
    const value = stringValue(color.value);
    const source = color.kind === 'schemeClr' ? stringValue(theme[value]).replace(/^#/u,'') : color.kind === 'sysClr'
      ? stringValue(color.lastColor) : color.kind === 'srgbClr' ? value : '';
    return /^[\da-f]{6}$/iu.test(source) ? ['#' + source] : [];
  });
  const source: Fields[] = plots.length ? plots.flatMap(plot => records(plot.series).map(series => ({
    ...series, mode: plot.type, axisIds: plot.axisIds, dataLabels: chartDataLabelOptions(series, plot),
  }))) : records(chart.series);
  // c:order controls drawing order. The stable c:idx remains the target of
  // colors, labels and filters, including after a source document reorders it.
  if (!plots.length && source.every(s => Number.isInteger(s.order))) source.sort((a,b)=>numeric(a.order)-numeric(b.order));
  const defaults = customColors.length ? customColors : standardColors;
  const paints = object(chart.seriesPaints);
  const sourcePalette = chart.plotOptions ? Array.from({length:Math.max(defaults.length,source.length)},(_,i) =>
    solidColor(paints[stringValue(source[i]?.index)]) || (customColors.length ? customColors[i % customColors.length] : undefined)
      || solidColor(theme['accent'+(i % 6+1)]) || itemAt(defaults, i % defaults.length)) : defaults;
  const blank = stringValue(chart.displayBlanksAs);
  const hiddenSeries = appearance.hiddenSeries ?? object(chart.seriesFilter).hiddenSeries;
  const hidden = new Set(isList(hiddenSeries) ? hiddenSeries : []);
  const preserveGaps = (chart.format === 'classic' || chart.plotOptions !== undefined) && (blank === 'gap' || blank === 'span');
  const series = source.map((item,index) => {
    const raw = dataPoints(isList(item.yValues) && item.yValues.length ? item.yValues : item.values);
    // Empty slots and numerical zero coincide on some plots, never in
    // the source grid or data table. Keep native slots for point identity.
    const blanks = new Set(preserveGaps || appearance.plot
      ? raw.flatMap((value,index) => value == null || value === '' ? [index] : []) : []);
    return {
      index: typeof item.index === 'number' ? item.index : index,
      paletteIndex: index,
      labelExtensions: item.labelExtensions,
      label: stringValue(item.name ?? item.title),
      labels: dataPoints(item.categories ?? item.categoryValues ?? item.xValues).map(value => String(value ?? '')),
      mode: stringValue(item.mode),
      trendlines: readChartTrendlines(item.trendlines),
      axisIds: isList(item.axisIds) ? item.axisIds : [],
      errors: records(item.errorBars),
      dataLabels: object(item.dataLabels),
      coordinates: dataPoints(item.xValues ?? item.categories ?? item.categoryValues),
      blanks, missing: preserveGaps ? blanks : new Set<number>(), span: blank === 'span',
      values: raw.map(value => {
        const amount = typeof value === 'string' ? Number(value) : numeric(value);
        return Number.isFinite(amount) ? amount : 0;
      }),
    };
  }).filter(item => item.values.length && !hidden.has(item.index));
  // Other PPTX plots use an ordinal palette. Keep the authored color when
  // filtering earlier series, including custom series paints and theme slots.
  const palette = chart.seriesFilter && hidden.size && !String(chart.chartType).startsWith('surface')
    ? series.map(item => itemAt(sourcePalette, item.paletteIndex % sourcePalette.length)) : sourcePalette;
  context.fillStyle = solidColor(appearance.areaColor ?? appearance.areaPaint) || '#fff';
  context.fillRect(0, 0, width, height);
  context.fillStyle = '#273443';
  context.textAlign = 'center';
  context.font = '18px sans-serif';
  const paintTitle = () => {
    context.save();
    context.fillStyle = '#273443';
    context.textAlign = 'center';
    context.font = object(appearance.alternateStyle).source === 'office-2010'
      ? String(numeric(appearance.titleTextPoints) || 18) + 'pt sans-serif' : '18px sans-serif';
    const box = chartTextAtLayout(context, title, width / 2, 25, width - 24, appearance.titleLayout, Boolean(scene));
    context.restore();
    if (box && (appearance.titlePresent === true || stringValue(chart.title)))
      scene?.push({ target: { kind: 'title' }, box, label: title, movable: appearance.titlePresent === true });
  };
  if (title && !appearance.titleLayout && !appearance.titleOverlay) paintTitle();
  if (!series.length) return result;
  if (chart.plotOptions && !plots.length && paintPptxChartFamily(context, chart, series, palette, scene)) {
    if (title && appearance.titleLayout) paintTitle();
    return result;
  }
  if (appearance.plot === 'column' && chart.direction !== 'bar' || appearance.plot === 'line') {
    paintPptxChart(context,width,height,series,appearance,theme,customColors,scene);
    if (title && (appearance.titleLayout || appearance.titleOverlay)) paintTitle();
    return result;
  }
  const kind = stringValue(chart.chartType ?? plots[0]?.type ?? chart.type).toLowerCase();
  const first = itemAt(series, 0);
  if (kind === 'radar') { paintRadarChart(context, width, height, series, palette, scene, stringValue(object(chart.plotOptions).radarStyle)); return result }
  if (kind === 'stock') { paintStockChart(context, width, height, chart, series, scene); return result }
  if (kind.includes('pie') || kind.includes('doughnut')) {
    const total = first.values.reduce((sum, value) => sum + Math.max(0, value), 0);
    if (!total) return result;
    const center = { x: width * .42, y: 172 }, radius = 111;
    const box = { x: center.x - radius, y: center.y - radius, width: radius * 2, height: radius * 2 };
    scene?.push({ target: { kind: 'plot' }, box });
    scene?.push({ target: { kind: 'series', seriesIndex: first.index }, box, label: first.label });
    let angle = -Math.PI / 2;
    for (const [index, value] of first.values.entries()) {
      const end = angle + Math.max(0, value) / total * Math.PI * 2;
      context.fillStyle = itemAt(palette, index % palette.length);
      context.beginPath();
      context.moveTo(width * .42, 172);
      context.arc(width * .42, 172, 111, angle, end);
      context.fill();
      if (end > angle) scene?.push({ target: { kind: 'point', seriesIndex: first.index, pointIndex: index }, box,
        ...optionalField('label', first.labels[index]), shape: { center, radius, start: angle, end } });
      angle = end;
    }
    context.textAlign = 'left';
    context.font = '14px sans-serif';
    first.labels.slice(0, 12).forEach((label, index) => {
      const y = 60 + index * 19;
      context.fillStyle = itemAt(palette, index % palette.length);
      context.fillRect(width * .65, y - 11, 12, 12);
      context.fillStyle = '#334052';
      context.fillText(label, width * .65 + 18, y, width * .33);
    });
    if (first.labels.length) scene?.push({ target: { kind: 'legend' },
      box: { x: width * .65, y: 49, width: width * .34, height: Math.min(12, first.labels.length) * 19 } });
    return result;
  }
  const legend = (chart.seriesLegend === true || !!chart.plotOptions && plots.length > 1) && chart.legend && series.some(item => item.label);
  if (legend) result.description = series.map(item => item.label).filter(Boolean).join(' · ');
  const equations = (titles: string[]) => {
    if (!titles.length) return;
    paintChartEquationLabels(context, width, titles);
    result.description = [result.description, ...titles].filter(Boolean).join(' · ');
  };
  const horizontal = (plots[0]?.direction ?? chart.direction) === 'bar';
  if (horizontal || kind.includes('scatter')) {
    if (horizontal) horizontalBars(context, width, height, series, !!legend, palette, appearance, theme, scene);
    else equations(scatterPlot(context, width, height, series, !!legend, palette, scene));
    if (legend) plainLegend(context, width, height, series, palette, 'bottom', scene);
    return result;
  }
  const legendPosition = stringValue(object(chart.legend).position) || 'bottom';
  const left = legend && legendPosition === 'left' ? 148 : 58;
  const top = legend && legendPosition === 'top' ? 69 : 45;
  const bottom = height - (legend && legendPosition === 'bottom' ? 65 : 47);
  const scales = chartValueScales(chart, series, top, bottom);
  const right = width - (legend && legendPosition === 'right' ? 115 : 23) - (scales.second ? 36 : 0);
  scene?.push({ target: { kind: 'plot' }, box: { x: left, y: top, width: right - left, height: bottom - top } });
  scene?.push({ target: { kind: 'axis', axis: 'value' }, box: { x: left - 37, y: top - 5, width: 37, height: bottom - top + 10 } });
  scene?.push({ target: { kind: 'axis', axis: 'category' }, box: { x: left, y: bottom, width: right - left, height: 21 } });
  if (scales.second) scene?.push({ target: { kind: 'axis', axis: 'secondary' }, box: { x: right, y: top, width: 36, height: bottom - top } });
  const count = Math.max(...series.map(item => item.values.length));
  const mixed = !!chart.plotOptions && plots.length > 1;
  const categoryAxes = mixed ? records(chart.axes).filter(axis=>axis.type==='category') : [];
  const spacing = new Map<ChartSeries,number>();
  const clusters = new Map<ChartSeries,ChartSeries[]>();
  // A secondary category axis can have a different number of categories.
  // Line series do not consume a slot among the primary clustered columns.
  if (mixed) for (const axis of categoryAxes) {
    const group = series.filter(item=>item.axisIds.includes(axis.id));
    const interval = (right-left)/Math.max(1,...group.map(item=>item.values.length));
    const bars = group.filter(item=>item.mode==='bar');
    for(const item of group) spacing.set(item,interval);
    for(const item of bars) clusters.set(item,bars);
  }
  const step = spacing.get(first) ?? (right - left) / Math.max(1, count);
  const dates = chartDateAxis(chart, series);
  result.dataset.categoryAxis = dates ? 'date' : 'category';
  result.dataset.valueAxisBounds = [scales.first.minimum, scales.first.maximum].join(':');
  if (scales.second) result.dataset.secondaryAxisBounds = [scales.second.minimum, scales.second.maximum].join(':');
  const xAt = (item: ChartSeries, index: number) => {
    const time = dates?.ratio(item.labels[index]);
    const interval=spacing.get(item)??step;
    return time === undefined ? left + interval * (index + .5) : left + interval / 2 + time * (right - left - interval);
  };
  context.font = '12px sans-serif';
  result.dataset.valueAxisTicks = scales.first.ticks.join(':');
  if (scales.second) result.dataset.secondaryAxisTicks = scales.second.ticks.join(':');
  for (const tick of scales.first.ticks) {
    const y = scales.first.number(tick);
    context.strokeStyle = '#dbe2eb';
    context.beginPath(); context.moveTo(left, y); context.lineTo(right, y); context.stroke();
    context.fillStyle = '#5a6878'; context.textAlign = 'right';
    context.fillText(Number(tick.toPrecision(5)).toString(), left - 5, y + 4);
  }
  for (const axis of [scales.first,scales.second]) if (axis) {
    const side = axis === scales.second;
    const x = side ? right : left;
    context.strokeStyle = side ? '#956459' : '#5a6878';
    for (const value of axis.minor) {
      const y = axis.number(value);
      context.beginPath(); context.moveTo(x,y); context.lineTo(x+(side?3:-3),y); context.stroke();
    }
    if (side) for (const value of axis.ticks) {
      context.fillStyle = '#956459';
      context.textAlign = 'left';
      context.fillText(Number(value.toPrecision(5)).toString(), right + 8, axis.number(value) + 4);
    }
  }
  const dataLabels: string[] = [];
  context.save();
  context.beginPath(); context.rect(left - 2, top - 3, right - left + 4, bottom - top + 6); context.clip();
  for (const [line, item] of series.entries()) {
    const scale = scales.forSeries(item), mapY = scale.number, baseline = scale.baseline;
    context.fillStyle = context.strokeStyle = itemAt(palette, line % palette.length);
    const mode = plots.length > 1 ? item.mode : kind;
    const cluster=clusters.get(item);
    const barCount=cluster?.length ?? series.length;
    const barIndex=cluster?.indexOf(item) ?? line;
    const bar=Math.min(30,(spacing.get(item)??step)*.76/barCount);
    const points: ChartRegion[] = [];
    const recordPoint = (index: number, box: ChartBox) => {
      if (scene) points.push({ target: { kind: 'point', seriesIndex: item.index, pointIndex: index }, box, ...optionalField('label', item.labels[index]) });
    };
    if (mode.includes('line') || mode.includes('area')) {
      const segments: { x: number; y: number }[][] = [];
      let segment: typeof segments[number] | undefined;
      for (const [index,value] of item.values.entries()) {
        if (item.missing.has(index)) { if (blank === 'gap') segment = undefined; continue }
        if (!segment) { segment = []; segments.push(segment) }
        segment.push({ x: xAt(item,index), y: mapY(value) });
      }
      for (const points of segments) {
        const first = itemAt(points, 0), last = itemAt(points, points.length - 1);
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
          context.beginPath(); context.arc(point.x,point.y,3.5,0,Math.PI*2); context.fill();
        }
      }
      if (scene) for (const [index, value] of item.values.entries()) {
        if (item.missing.has(index)) continue;
        const x = xAt(item, index), y = mapY(value);
        recordPoint(index, { x: x - 3.5, y: y - 3.5, width: 7, height: 7 });
      }
    } else {
      item.values.forEach((value, index) => {
        const box = { x: xAt(item, index) + (barIndex - barCount / 2) * bar,
          y: Math.min(mapY(baseline), mapY(value)), width: bar, height: Math.abs(mapY(value) - mapY(baseline)) };
        context.fillRect(box.x, box.y, box.width, box.height);
        recordPoint(index, box);
      });
    }
    if (scene) {
      addChartSeriesRegion(scene, item.index, item.label, points.map(point => point.box));
      scene.push(...points);
    }
    const shift = mode.includes('line') || mode.includes('area') ? 0 : (barIndex - (barCount - 1) / 2) * bar;
    const x = (index: number) => xAt(item, index) + shift;
    paintFixedErrorBars(context, item, x, scale);
    dataLabels.push(...paintChartDataLabels(context, item, x, scale, top, value => dates?.label(value) || value));
  }
  context.restore();
  context.fillStyle = '#5a6878';
  context.textAlign = 'center';
  for (const [index, label] of first.labels.entries()) if (step >= 14 || index % Math.ceil(50 / step) === 0) {
    context.fillText(dates?.label(label) || label, xAt(first, index), bottom + 17, Math.max(25, step - 3));
  }
  if (legend) plainLegend(context, width, height, series, palette, legendPosition, scene);
  if (dataLabels.length) result.description = [result.description, ...dataLabels].filter(Boolean).join(' · ');
  equations(series.flatMap(item => paintLinearTrendline(context, item, index => index + 1, index => xAt(item, index), scales.forSeries(item).number)));
  return result;
}

function plainLegend(context: ChartCanvas, width: number, height: number, series: ChartSeries[], palette: string[],
  position = 'bottom', scene?: ChartScene) {
  const items = series.slice(0, 6), left = 58, slot = (width - 81) / items.length;
  context.textAlign = 'left';
  context.font = '12px sans-serif';
  const boxes: ChartBox[] = [];
  for (const [index, item] of items.entries()) {
    const side = position === 'right' || position === 'left';
    const x = position === 'left' ? 14 : position === 'right' ? width - 104 : left + slot * index;
    const y = position === 'top' ? 40 : side ? 50 + index * 18 : height - 21;
    context.fillStyle = itemAt(palette, index % palette.length);
    context.fillRect(x, y, 11, 11);
    context.fillStyle = '#334052';
    context.fillText(item.label, x + 16, y + 9, side ? 84 : slot - 20);
    if (scene) boxes.push({ x, y, width: (side ? 84 : slot - 20) + 16, height: 13 });
  }
  const box = chartBoxUnion(boxes);
  if (box) scene?.push({ target: { kind: 'legend' }, box });
}

function horizontalBars(context: ChartCanvas, width: number, height: number, series: ChartSeries[],
  legend: boolean, palette: string[], appearance: Fields, theme: Fields, scene?: ChartScene): void {
  const left = 110, right = width - 25, top = 46, bottom = height - (legend ? 65 : 43);
  const values = series.flatMap(series => series.values);
  const max = Math.max(1, ...values), min = Math.min(0, ...values);
  const x = (value: number) => left + (value - min) / (max - min) * (right - left);
  const count = Math.max(...series.map(item => item.values.length));
  const band = (bottom - top) / count, bar = Math.min(26, band * .82 / series.length);
  scene?.push({ target: { kind: 'plot' }, box: { x: left, y: top, width: right - left, height: bottom - top } });
  scene?.push({ target: { kind: 'axis', axis: 'category' }, box: { x: 8, y: top, width: left - 8, height: bottom - top } });
  scene?.push({ target: { kind: 'axis', axis: 'value' }, box: { x: left, y: bottom, width: right - left, height: 21 } });
  context.font = '12px sans-serif';
  context.textAlign = 'center';
  for (let tick = 0; tick < 5; tick++) {
    const value = min + (max - min) * tick / 4;
    plotGridLine(context, x(value), top, x(value), bottom);
    context.fillStyle = '#5a6878';
    context.fillText(String(Number(value.toPrecision(3))), x(value), bottom + 16);
  }
  for (const [number, item] of series.entries()) {
    const model = records(appearance.series).find(itemStyle=>itemStyle.index === item.index);
    const base = solidColor(model?.fillColor ?? model?.fillPaint) || (model && solidColor(theme['accent'+(item.index%6+1)])) || itemAt(palette, number % palette.length);
    const boxes: ChartBox[] = [];
    item.values.forEach((value, index) => {
      const box = { x: Math.min(x(0), x(value)), y: top + band * (index + .5) + (number - series.length / 2) * bar,
        width: Math.abs(x(value) - x(0)), height: bar };
      const indices: readonly unknown[] | undefined = isList(model?.indices) ? model.indices : undefined;
      const original = indices?.[index];
      const pointIndex = typeof original === "number" ? original : index;
      context.fillStyle = solidColor(object(model?.pointColors)[pointIndex] ?? object(model?.pointPaints)[pointIndex]) || base;
      context.fillRect(box.x, box.y, box.width, box.height);
      if (scene) {
        boxes.push(box);
        scene.push({ target: { kind: 'point', seriesIndex: item.index, pointIndex }, box, ...optionalField('label', item.labels[index]) });
      }
    });
    if (scene) addChartSeriesRegion(scene, item.index, item.label, boxes);
  }
  context.fillStyle = '#5a6878';
  context.textAlign = 'right';
  series[0]?.labels.forEach((title, index) => context.fillText(title, left - 7, top + band * (index + .5) + 4, left - 14));
}

function scatterPlot(context: ChartCanvas, width: number, height: number, series: ChartSeries[],
  legend: boolean, palette: string[], scene?: ChartScene): string[] {
  const left = 58, top = 45, bottom = height - (legend ? 65 : 47), right = width - 23;
  const points = series.map(item => item.values.flatMap((value, index) => {
    const input = item.coordinates[index];
    if (typeof input !== 'number' && (typeof input !== 'string' || !input.trim())) return [];
    const x = Number(input);
    return Number.isFinite(x) ? [{ x, y: value, index }] : [];
  }));
  const coordinates = points.flat();
  if (!coordinates.length) return [];
  const bounds = (key: 'x' | 'y') => {
    const values = coordinates.map(item => item[key]);
    const min = Math.min(...values);
    return { min, span: Math.max(...values) - min || 1 };
  };
  const x = bounds('x'), y = bounds('y');
  const projectX = (value: number) => left + (value - x.min) / x.span * (right - left);
  const projectY = (value: number) => bottom - (value - y.min) / y.span * (bottom - top);
  scene?.push({ target: { kind: 'plot' }, box: { x: left, y: top, width: right - left, height: bottom - top } });
  scene?.push({ target: { kind: 'axis', axis: 'category' }, box: { x: left, y: bottom, width: right - left, height: 22 } });
  scene?.push({ target: { kind: 'axis', axis: 'value' }, box: { x: left - 42, y: top, width: 42, height: bottom - top } });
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
    context.fillStyle = itemAt(palette, index % palette.length);
    const model = itemAt(series, index), boxes: ChartBox[] = [];
    for (const point of item) {
      const x = projectX(point.x), y = projectY(point.y);
      context.beginPath();
      context.arc(x, y, 4.5, 0, Math.PI * 2);
      context.fill();
      if (scene) {
        const box = { x: x - 4.5, y: y - 4.5, width: 9, height: 9 };
        boxes.push(box);
        scene.push({ target: { kind: 'point', seriesIndex: model.index, pointIndex: point.index }, box, ...optionalField('label', model.labels[point.index]) });
      }
    }
    if (scene) addChartSeriesRegion(scene, model.index, model.label, boxes);
  }
  return series.flatMap(item => {
    const number = (index: number) => Number(item.coordinates[index]);
    return paintLinearTrendline(context, item, number, index => projectX(number(index)), projectY);
  });
}

function plotGridLine(context: ChartCanvas, x: number, y: number, endX: number, endY: number) {
  context.strokeStyle = '#dbe2eb';
  context.beginPath();
  context.moveTo(x, y);
  context.lineTo(endX, endY);
  context.stroke();
}
