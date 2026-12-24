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
import { optionalField, itemAt, isList, numeric, object, records, solidColor } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { ChartSeries } from './office-chart-special.js';
import { addChartSeriesRegion } from './slide-chart-scene.js';
import type { ChartBox, ChartScene } from './slide-chart-scene.js';

const tau = 2 * Math.PI;
const frame = { x: 70, y: 50, width: 530, height: 220 };
const text = (value: number) => String(Number(value.toPrecision(7)));
function range(values: number[], axis?: Fields, continuous = false) {
  let min = 0, max = 0;
  for (const value of values) { min = Math.min(min, value); max = Math.max(max, value) }
  // Calendar serials and narrow scientific ranges should not collapse to a
  // single pixel just because a continuous axis has no explicit minimum.
  if (continuous && values.length > 1) {
    let low = Infinity, high = -Infinity;
    for (const value of values) { low = Math.min(low,value); high = Math.max(high,value) }
    const span = high - low;
    if (span > 0 && (low > span || high < -span)) {
      min = low - span / 8;
      max = high + span / 8;
    }
  }
  if (typeof axis?.minimum === 'number') min = axis.minimum;
  if (typeof axis?.maximum === 'number') max = axis.maximum;
  if (max <= min) max = min + 1;
  const ratio = (value: number) => axis?.reversed ? (max - value) / (max - min) : (value - min) / (max - min);
  const x = (value: number) => frame.x + ratio(value) * frame.width;
  const y = (value: number) => frame.y + (1 - ratio(value)) * frame.height;
  return { x, y, min, max };
}

function grid(ctx: ChartCanvas, axis: ReturnType<typeof range>, horizontal: boolean, scene?: ChartScene) {
  const { x, y, width, height } = frame;
  ctx.font = '12px sans-serif';
  ctx.textAlign = horizontal ? 'center' : 'right';
  ctx.fillStyle = '#526278';
  for (let i = 0; i <= 5; i++) {
    const value = axis.min + (axis.max - axis.min) * i / 5;
    ctx.strokeStyle = value === 0 ? '#697c8e' : '#dbe2eb';
    ctx.beginPath();
    if (horizontal) {
      ctx.moveTo(axis.x(value), y); ctx.lineTo(axis.x(value), y + height);
      ctx.fillText(text(value), axis.x(value), y + height + 18);
    } else {
      ctx.moveTo(x, axis.y(value)); ctx.lineTo(x + width, axis.y(value));
      ctx.fillText(text(value), x - 7, axis.y(value) + 4);
    }
    ctx.stroke();
  }
  scene?.push({ target: { kind: 'axis', axis: horizontal ? 'category' : 'value' }, box: horizontal
    ? { x, y: y + height, width, height: 20 } : { x: x - 49, y, width: 49, height } });
}

function rings(ctx: ChartCanvas, rows: ChartSeries[], palette: string[], options: Fields, scene?: ChartScene) {
  const center = { x: 255, y: 171 };
  const outer = 116, hole = outer * Math.max(0, Math.min(.9, numeric(options.holeSize) / 100));
  const band = (outer - hole) / rows.length;
  const box = { x: center.x - outer, y: center.y - outer, width: outer * 2, height: outer * 2 };
  scene?.push({ target: { kind: 'plot' }, box });
  for (const [row, series] of rows.entries()) {
    const total = series.values.reduce((sum, value) => sum + Math.abs(value), 0);
    if (!total) continue;
    const innerRadius = hole + band * row, radius = innerRadius + band;
    let start = (-90 + numeric(options.firstSliceAngle)) * Math.PI / 180;
    scene?.push({ target: { kind: 'series', seriesIndex: series.index }, box, label: series.label });
    for (const [pointIndex, value] of series.values.entries()) {
      if (!value) continue;
      const end = start + tau * Math.abs(value) / total;
      ctx.beginPath(); ctx.arc(center.x, center.y, radius, start, end);
      if (innerRadius > 0) ctx.arc(center.x, center.y, innerRadius, end, start, true);
      else ctx.lineTo(center.x, center.y);
      ctx.closePath(); ctx.fillStyle = itemAt(palette, pointIndex % palette.length); ctx.fill();
      ctx.strokeStyle = '#fff'; ctx.lineWidth = 1; ctx.stroke();
      scene?.push({ target: { kind: 'point', seriesIndex: series.index, pointIndex }, box,
        ...optionalField('label', series.labels[pointIndex]), shape: { center, start, end, innerRadius, radius } });
      if (options.showLabels && (end - start) * radius > 31 && band >= 13) {
        const angle = (start + end) / 2, distance = innerRadius + band * .58;
        const x = center.x + Math.cos(angle) * distance, y = center.y + Math.sin(angle) * distance;
        ctx.font = 'bold 12px sans-serif'; ctx.textAlign = 'center'; ctx.fillStyle = '#fff';
        ctx.fillText(text(value), x, y + 4, band);
        scene?.push({ target: { kind: 'label', seriesIndex: series.index, pointIndex },
          box: { x: x - 10, y: y - 7, width: 20, height: 14 }, label: text(value) });
      }
      start = end;
    }
  }
  ctx.font = '13px sans-serif'; ctx.textAlign = 'left';
  itemAt(rows, 0).labels.slice(0, 11).forEach((label, index) => {
    const y = 60 + index * 19;
    ctx.fillStyle = itemAt(palette, index % palette.length); ctx.fillRect(435, y - 10, 11, 11);
    ctx.fillStyle = '#334052'; ctx.fillText(label, 453, y, 156);
  });
  scene?.push({ target: { kind: 'legend' }, box: { x: 435, y: 49, width: 174, height: 19 * Math.min(11, itemAt(rows, 0).labels.length) } });
}

function xyPlot(ctx: ChartCanvas, chart: Fields, rows: ChartSeries[], palette: string[], scene?: ChartScene) {
  const axes = records(chart.axes);
  const x = range(rows.flatMap(row => row.coordinates.map(Number).filter(Number.isFinite)), axes.find(axis=>axis.position==='bottom' || axis.position==='top') ?? axes[0],true);
  const y = range(rows.flatMap(row => row.values), axes.find(axis=>axis.position==='left' || axis.position==='right') ?? axes[1],true);
  scene?.push({ target: { kind: 'plot' }, box: frame });
  grid(ctx, x, true, scene); grid(ctx, y, false, scene);
  const visible = new Set(rows.map(row => row.index));
  const source = records(chart.series).filter(row => visible.has(numeric(row.index)));
  const factor = numeric(object(chart.plotOptions).bubbleScale ?? 100) / 100;
  let largest = 1;
  for (const row of source) if (isList(row.bubbleSizes)) for (const amount of row.bubbleSizes) largest = Math.max(largest, numeric(amount));
  for (const [i, row] of rows.entries()) {
    const boxes: ChartBox[] = [];
    const bubbleSizes = source.find(item => item.index === row.index)?.bubbleSizes;
    const sizes: readonly unknown[] | undefined = isList(bubbleSizes) ? bubbleSizes : undefined;
    for (const [index, value] of row.values.entries()) {
      const coordinate = row.coordinates[index];
      if (row.missing?.has(index) || coordinate === '' || !Number.isFinite(Number(coordinate))) continue;
      const center = { x: x.x(Number(coordinate)), y: y.y(value) };
      const radius = chart.chartType === 'bubble' && sizes
        ? 23 * factor * Math.sqrt(Math.max(0, numeric(sizes[index])) / largest) : 4;
      if (!radius || center.x < frame.x || center.x > frame.x + frame.width || center.y < frame.y || center.y > frame.y + frame.height) continue;
      ctx.beginPath(); ctx.arc(center.x, center.y, radius, 0, tau);
      ctx.globalAlpha = .7; ctx.strokeStyle = ctx.fillStyle = itemAt(palette, i % palette.length); ctx.fill(); ctx.globalAlpha = 1; ctx.stroke();
      const box = { x: center.x - radius, y: center.y - radius, width: 2 * radius, height: 2 * radius };
      boxes.push(box);
      scene?.push({ target: { kind: 'point', seriesIndex: row.index, pointIndex: index }, label: row.label, box,
        shape: { center, radius, start: 0, end: tau } });
    }
    if (scene) addChartSeriesRegion(scene, row.index, row.label, boxes);
  }
}

function surface(ctx: ChartCanvas, rows: ChartSeries[], options: Fields, palette: string[], scene?: ChartScene) {
  const count = itemAt(rows, 0).values.length;
  if (count < 2 || rows.length < 2 || rows.some(row => row.values.length !== count)) return;
  const bands = isList(options.bandColors) ? options.bandColors.map(solidColor).filter(Boolean) : [];
  const colors = bands.length ? bands : palette;
  const { min, max } = range(rows.flatMap(row => row.values));
  const step = frame.width / (count - 1), depth = frame.height / (rows.length - 1);
  const x = (i: number) => frame.x + i * step, y = (i: number) => frame.y + frame.height - i * depth;
  scene?.push({ target: { kind: 'plot' }, box: frame });
  // surfaceChart is the contour (top) view. Interpolate grid samples before quantising the color bands.
  for (let row = 0; row < rows.length - 1; row++) for (let col = 0; col < count - 1; col++) {
    const near = itemAt(rows, row).values, far = itemAt(rows, row+1).values;
    const nx = Math.min(32, Math.ceil(step)), ny = Math.min(32, Math.ceil(depth));
    for (let j = 0; j < ny; j++) for (let i = 0; i < nx; i++) {
      const u = (i + .5) / nx, v = (j + .5) / ny;
      const interpolate = (values: number[]) => itemAt(values, col) * (1 - u) + itemAt(values, col + 1) * u;
      const value = interpolate(near) * (1 - v) + interpolate(far) * v;
      ctx.fillStyle = itemAt(colors, Math.min(colors.length - 1, Math.floor((value - min) / (max - min) * colors.length)));
      ctx.fillRect(x(col + i/nx), y(row + (j + 1)/ny), step/nx + .6, depth/ny + .6);
    }
  }
  ctx.font = '11px sans-serif'; ctx.fillStyle = '#354258';
  for (const [r, row] of rows.entries()) {
    ctx.textAlign = 'right'; ctx.fillText(row.label, frame.x - 6, y(r) + 4, frame.x - 8);
    const boxes: ChartBox[] = [];
    for (const [i, label] of row.labels.entries()) {
      if (!r) { ctx.textAlign = 'center'; ctx.fillText(label, x(i), y(0) + 16, step) }
      const box = { x: x(i) - 4, y: y(r) - 4, width: 8, height: 8 };
      boxes.push(box);
      scene?.push({ target: { kind: 'point', seriesIndex: row.index, pointIndex: i }, box, label });
    }
    if (scene) addChartSeriesRegion(scene, row.index, row.label, boxes);
  }
}

function stacked(ctx: ChartCanvas, chart: Fields, rows: ChartSeries[], palette: string[], scene?: ChartScene) {
  const count = itemAt(rows, 0).values.length;
  if (!count || rows.some(row => row.values.length !== count)) return;
  const horizontal = chart.direction === 'bar', percent = object(chart.plotOptions).grouping === 'percentStacked';
  const positive = new Float64Array(count), negative = new Float64Array(count), totals = new Float64Array(count);
  if (percent) for (const row of rows) row.values.forEach((v,i) => { totals[i] = itemAt(totals, i) + Math.abs(v) });
  const bands = rows.map(row => row.values.map((value, i) => {
    const offsets = value >= 0 ? positive : negative;
    const start = itemAt(offsets, i);
    offsets[i] = start + (percent ? value * 100 / (totals[i] || 1) : value);
    return { start, end: itemAt(offsets, i) };
  }));
  const scale = range([...negative, ...positive], records(chart.axes)[1]);
  scene?.push({ target: { kind: 'plot' }, box: frame });
  grid(ctx, scale, horizontal, scene);
  const stride = (horizontal ? frame.height : frame.width) / count;
  const category = (i: number) => (horizontal ? frame.y : frame.x) + (i + .5) * stride;
  const thickness = Math.min(58, stride * .7);
  for (const [r, row] of rows.entries()) {
    const coords = itemAt(bands, r);
    const boxes: ChartBox[] = [];
    ctx.fillStyle = ctx.strokeStyle = itemAt(palette, r % palette.length);
    if (chart.chartType !== 'bar') {
      ctx.beginPath();
      coords.forEach((pt, i) => ctx.lineTo(category(i), scale.y(pt.end)));
      if (chart.chartType === 'area') {
        for (let i = count - 1; i >= 0; i--) ctx.lineTo(category(i), scale.y(itemAt(coords, i).start));
        ctx.closePath(); ctx.fill();
      } else ctx.stroke();
    }
    for (const [i, { start, end }] of coords.entries()) {
      if (row.missing?.has(i)) continue;
      const a = Math.min(start, end), b = Math.max(start, end);
      const box = chart.chartType !== 'bar' ? { x: category(i) - 4, y: scale.y(end) - 4, width: 8, height: 8 }
        : horizontal ? { x: scale.x(a), y: category(i) - thickness / 2, width: scale.x(b) - scale.x(a), height: thickness }
          : { x: category(i) - thickness / 2, y: scale.y(b), width: thickness, height: scale.y(a) - scale.y(b) };
      if (chart.chartType === 'bar') ctx.fillRect(box.x, box.y, box.width, box.height);
      boxes.push(box);
      scene?.push({ target: { kind: 'point', seriesIndex: row.index, pointIndex: i }, box, ...optionalField('label', row.labels[i]) });
    }
    if (scene) addChartSeriesRegion(scene, row.index, row.label, boxes);
  }
  ctx.fillStyle = '#354258'; ctx.textAlign = horizontal ? 'right' : 'center';
  itemAt(rows, 0).labels.forEach((label,i) => {
    if (horizontal) ctx.fillText(label, frame.x - 5, category(i) + 4, frame.x - 8);
    else ctx.fillText(label, category(i), frame.y + frame.height + 17, stride);
  });
}

export function paintPptxChartFamily(ctx: ChartCanvas, chart: Fields, series: ChartSeries[], palette: string[], scene?: ChartScene) {
  const options = object(chart.plotOptions);
  if (chart.chartType === 'doughnut' || chart.chartType === 'pie' && (options.firstSliceAngle || options.showLabels)) {
    rings(ctx, series, palette, options, scene);
  } else if (chart.chartType === 'surface') surface(ctx, series, options, palette, scene);
  else if (chart.chartType === 'bubble' || chart.chartType === 'scatter') xyPlot(ctx, chart, series, palette, scene);
  else if (options.grouping === 'stacked' || options.grouping === 'percentStacked') stacked(ctx, chart, series, palette, scene);
  else return false;
  return true;
}
