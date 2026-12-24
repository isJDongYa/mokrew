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
import { chartConnections, chartStatistics, paintChartStatistics } from './pptx-chart-line-features.js';
import { itemAt, isList, numeric, object, records, solidColor, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { addChartSeriesRegion, chartBoxIntersection, chartBoxUnion, chartManualPosition, chartTextAtLayout, chartTextBox } from './slide-chart-scene.js';
import type { ChartBox, ChartElement, ChartRegion, ChartScene } from './slide-chart-scene.js';

type Series = { index: number; labelExtensions?: unknown; blanks: Set<number>; span: boolean; label: string; labels: string[]; values: number[]; missing?: Set<number> };
const colors = ['#4F81BD','#C0504D','#9BBB59','#8064A2','#4BACC6','#F79646'];

function chartLabelValue(value: number, format: unknown): string {
  const data = object(format), code = stringValue(data.code);
  const parts = /^(#,##)?0(?:\.(0{1,6}))?(%)?$/u.exec(code);
  if (!parts || data.sourceLinked === true) return String(value);
  const places = parts[2]?.length ?? 0;
  return value.toLocaleString('en-US', { style: parts[3] ? 'percent' : 'decimal',
    useGrouping: Boolean(parts[1]), minimumFractionDigits: places, maximumFractionDigits: places });
}

function chartTicks(min: number,max: number,step: number): number[] {
  const output: number[] = [];
  for (let index = 0; index <= 120; index++) {
    const value = min + index * step;
    if (value > max + step * 1e-7) break;
    output.push(value);
  }
  return output;
}

function markerPath(context: ChartCanvas, centerX: number, centerY: number, radius: number, symbol: string): void {
  if (symbol === 'none') return;
  context.beginPath();
  if (symbol === 'circle' || symbol === 'dot' || symbol === 'picture') {
    context.arc(centerX,centerY,symbol === 'dot' ? radius*.55 : radius,0,Math.PI*2);
  } else if (symbol === 'plus' || symbol === 'x' || symbol === 'dash') {
    const diagonal = symbol === 'x' ? radius : 0;
    context.moveTo(centerX-radius,centerY-diagonal);
    context.lineTo(centerX+radius,centerY+diagonal);
    if (symbol !== 'dash') {
      context.moveTo(centerX+diagonal,centerY-radius);
      context.lineTo(centerX-diagonal,centerY+radius);
    }
    context.stroke();
    return;
  } else {
    const sides = symbol === 'triangle' ? 3 : symbol === 'star' ? 10 : 4;
    for (let index = 0; index < sides; index++) {
      const angle = (index / sides * 2 - (symbol === 'square' ? .25 : .5)) * Math.PI;
      const distance = symbol === 'star' && index % 2 ? radius*.45 : radius;
      context.lineTo(centerX+Math.cos(angle)*distance,centerY+Math.sin(angle)*distance);
    }
    context.closePath();
  }
  context.fill();
}

function paintDataTable(
  context: ChartCanvas, table: Fields, series: Series[], left: number, top: number,
  step: number, rowHeight: number, ink: (index: number) => string,
): void {
  const columns = Math.max(1,...series.map(item => item.values.length));
  const headerWidth = Math.max(44,Math.min(left-7,112));
  const start = Math.max(3,left - headerWidth);
  const right = left + step * columns;
  const bottom = top + (series.length+1) * rowHeight;
  context.save();
  context.fillStyle = '#ffffff';
  context.fillRect(start,top,right-start,bottom-top);
  context.strokeStyle = '#b3bfc9';
  context.lineWidth = 1;
  if (table.outline) context.strokeRect(start,top,right-start,bottom-top);
  context.beginPath();
  if (table.vertical) for (let column = 0; column < columns; column++) {
    const x = left + column * step;
    context.moveTo(x,top); context.lineTo(x,bottom);
  }
  if (table.horizontal) for (let row = 1; row <= series.length; row++) {
    const y = top + row * rowHeight;
    context.moveTo(start,y); context.lineTo(right,y);
  }
  context.stroke();
  context.font = String(Math.min(11,rowHeight-4)) + 'px sans-serif';
  context.textBaseline = 'middle';
  context.textAlign = 'center';
  context.fillStyle = '#394552';
  series[0]?.labels.forEach((label,column) => context.fillText(label,left+step*(column+.5),top+rowHeight/2,step-6));
  for (const [index,item] of series.entries()) {
    const y = top + (index+1.5) * rowHeight;
    if (table.keys) {
      context.fillStyle = ink(index);
      context.fillRect(start+4,y-3,7,6);
    }
    context.fillStyle = '#394552';
    context.textAlign = 'left';
    const labelOffset = table.keys ? 15 : 4;
    context.fillText(item.label,start+labelOffset,y,left-start-labelOffset-3);
    context.textAlign = 'center';
    item.values.forEach((value,column) => {
      if (!item.blanks.has(column)) context.fillText(String(value),left+step*(column+.5),y,step-6);
    });
  }
  context.restore();
}

// Piecewise cubic interpolation in plot coordinates. Flatten each interval
// once: the canvas and the pointer use the very same clipped line segments.
function seriesLine(context: ChartCanvas, item: Series, smooth: boolean, plot: ChartBox,
  mapX: (index: number) => number, mapY: (value: number) => number, scene?: ChartScene) {
  const y = (index: number) => mapY(itemAt(item.values, index));
  const next = (index: number) => {
    while (++index < item.values.length && item.missing?.has(index)) { /* omit gaps */ }
    return index;
  };
  const connected = (a: number, b: number) => a >= 0 && b < item.values.length && (item.span || b === a + 1);
  // A weighted harmonic mean keeps each span within its adjacent values.
  // At a peak, trough or plateau, a tilted tangent would clip the curve
  // at an automatic axis bound, leaving a visible gap and a stale hit area.
  const tangent = (a:number, b:number, c:number) => {
    const left = b-a, right = c-b;
    const low = (y(b)-y(a))/left, high = (y(c)-y(b))/right;
    if (!low || !high || Math.sign(low) !== Math.sign(high)) return 0;
    return 3*(left+right) / ((2*right+left)/low + (2*left+right)/high);
  };
  context.beginPath();
  let previous = -1;
  for (let i = next(-1), j = next(i); i < item.values.length; previous = i, i = j, j = next(i)) {
    const x0 = mapX(i), y0 = y(i);
    if (!connected(previous, i)) context.moveTo(x0, y0);
    if (!connected(i, j)) continue;
    const dx = mapX(j) - x0, dy = y(j) - y0;
    let q = 0, r = 0, slope = dy, count = 1;
    if (smooth) {
      const after = next(j);
      if (connected(previous, i)) slope = tangent(previous,i,j) * (j - i);
      const end = connected(j, after) ? tangent(i,j,after) * (j - i) : dy;
      q = 3 * dy - 2 * slope - end;
      r = slope + end - 2 * dy;
      // Linear interpolation error is bounded by max |y''| / (8 n²).
      const curvature = Math.max(Math.abs(2*q), Math.abs(2*q + 6*r));
      count = Math.max(1, Math.min(32, Math.ceil(Math.sqrt(curvature / 2))));
    }
    let from = { x:x0, y:y0 };
    for (let piece = 1; piece <= count; piece++) {
      const t = piece / count;
      const to = { x:x0 + t*dx, y:piece === count ? y(j) : y0 + t*(slope + t*(q + t*r)) };
      context.lineTo(to.x,to.y);
      if (scene) {
        const box = chartBoxIntersection({ x:from.x, y:Math.min(from.y,to.y),
          width:to.x-from.x, height:Math.abs(to.y-from.y) }, plot);
        if (box) scene.push({ target:{ kind:'series', seriesIndex:item.index }, box, label:item.label, shape:{from,to} });
      }
      from = to;
    }
  }
  context.stroke();
}

export function paintPptxChart(
  context: ChartCanvas, width: number, height: number, series: Series[], appearance: Fields, theme: Fields, palette: string[],
  scene?: ChartScene,
): void {
  const legend = object(appearance.legend);
  const position = stringValue(legend.position);
  const axes = object(appearance.axisTitles);
  const titleX = stringValue(axes.category), titleY = stringValue(axes.value);
  const leftLegend = position === 'l', rightLegend = position === 'r' || position === 'tr';
  const sideLegend = leftLegend || rightLegend;
  const inLayout = !legend.overlay;
  const layout = object(appearance.layout);
  const x = numeric(layout.x), y = numeric(layout.y), w = numeric(layout.width), h = numeric(layout.height);
  // Omitted size modes are proportional. Keep the original declarations in
  // the chart model and use one plot rectangle for painting and hit testing.
  const factor = (mode: unknown) => mode === undefined || mode === 'factor';
  const manual = layout.target === 'inner' && layout.xMode === 'edge' && layout.yMode === 'edge'
    && factor(layout.wMode) && factor(layout.hMode) && x >= 0 && y >= 0 && w > 0 && h > 0 && x + w <= 1 && y + h <= 1;
  const left = manual ? x * width : 52 + (titleY ? 19 : 0) + (leftLegend && inLayout ? 116 : 0);
  const right = manual ? (x + w) * width : width - 27 - (rightLegend && inLayout ? 125 : 0);
  const top = manual ? y * height : (appearance.titleOverlay || appearance.titlePresent === false ? 17 : 49) + (position === 't' && inLayout ? 24 : 0);
  const table = object(appearance.dataTable);
  const rowHeight = Math.max(10,Math.min(18,Math.floor(height*.35/(series.length+1))));
  const below = (titleX ? 18 : 0) + (position === 'b' && inLayout ? 25 : 0);
  const tableSpace = appearance.dataTable ? 8 + rowHeight*(series.length+1) : 36;
  const lateBottom = height - below - tableSpace;
  const bottom = manual ? Math.min((y+h)*height, appearance.dataTable ? lateBottom : height) : lateBottom;
  const plot = { x: left, y: top, width: right - left, height: bottom - top };
  if (appearance.plotColor || appearance.plotPaint) {
    context.fillStyle=solidColor(appearance.plotColor ?? appearance.plotPaint)||'#fff';
    context.fillRect(plot.x,plot.y,plot.width,plot.height);
  }
  scene?.push({ target: { kind: 'plot' }, box: plot });
  const stats = chartStatistics(series,appearance);
  const values = series.flatMap(item => item.blanks.size
    ? item.values.filter((_,i) => !item.blanks.has(i)) : item.values).concat(stats.range);
  const scale = object(appearance.scale);
  const base = numeric(scale.logBase);
  const logarithmic = base >= 2 && base <= 1000 && values.length > 0 && values.every(value => value > 0)
    && (scale.min === undefined || numeric(scale.min) > 0) && (scale.max === undefined || numeric(scale.max) > 0);
  const log = (value: number) => Math.log(value)/Math.log(base);
  const min = logarithmic ? numeric(scale.min) || base ** Math.floor(log(Math.min(...values)))
    : typeof scale.min === 'number' ? scale.min : Math.min(0,...values);
  const max = logarithmic ? Math.max(numeric(scale.max) || base ** Math.ceil(log(Math.max(...values))),min * (1+1e-8))
    : Math.max(typeof scale.max === 'number' ? scale.max : Math.max(1,...values),min + .001);
  const tickStep = numeric(scale.step) > 0 ? numeric(scale.step) : (max-min) / 4;
  const logTicks = logarithmic ? chartTicks(Math.ceil(log(min)-1e-9),Math.floor(log(max)+1e-9),1).map(index => base**index) : [];
  const ticks = logarithmic ? logTicks : chartTicks(min,max,tickStep);
  const columns = Math.max(1,...series.map(item => item.values.length));
  const step = (right-left) / (columns+stats.forward);
  const ratio = logarithmic ? (value: number) => (log(value)-log(min)) / (log(max)-log(min))
    : (value: number) => (value-min) / (max-min);
  const mapY = (value: number) => bottom - ratio(logarithmic && value<=0 ? min : value) * (bottom-top);
  const mapX = (index: number) => left + step * (index+.5);
  const linePlot = appearance.plot === 'line';
  const models = records(appearance.series);
  const ink = (index: number) => {
    const model = models.find(s => s.index === itemAt(series, index).index);
    const explicit = solidColor(model?.fillColor ?? model?.fillPaint);
    if (explicit) return explicit;
    // c:order sets the visual order. Theme colors follow c:idx even
    // when another series moves or is filtered out.
    const identity = itemAt(series, index).index;
    const source = Number.isSafeInteger(identity) && identity >= 0 ? identity : index;
    if (appearance.style === 11 || appearance.style === 27) {
      const base = (solidColor(theme.accent1) || itemAt(colors, 0)).slice(1);
      const amount = Math.min(.75, source * .36);
      return '#' + [0, 2, 4].map(at => Math.round(parseInt(base.slice(at, at + 2), 16) * (1 - amount)
        + 255 * amount).toString(16).padStart(2, '0')).join('');
    }
    return palette.length ? itemAt(palette, source % palette.length)
      : solidColor(theme['accent' + (source % colors.length + 1)]) || itemAt(colors, source % colors.length);
  };
  const fill = (index: number, from: number, to: number) => {
    const color = ink(index);
    if ((appearance.style !== 26 && appearance.style !== 27) || Math.abs(to-from) < 1) return color;
    const gradient = context.createLinearGradient(0,from,0,to);
    gradient.addColorStop(0,color);
    const hex = color.slice(1);
    const tint = [0,2,4].map(at => Math.round((parseInt(hex.slice(at,at+2),16) + 255) / 2));
    gradient.addColorStop(1,'rgb(' + tint.join(',') + ')');
    return gradient;
  };

  // [MS-ODRAWXML] 2.7.4.1 applies the 75% tint to different theme slots
  // on either side of style 132. Keep the classic and fallback paths intact.
  const primary = object(appearance.alternateStyle);
  const modern = primary.source === 'office-2010';
  const style = numeric(primary.primary);
  const tint = (base: string, fraction: number) => '#' + [1,3,5].map(i =>
    Math.round(parseInt(base.slice(i,i+2),16)*(1-fraction)+255*fraction).toString(16).padStart(2,'0')).join('');
  const inkBase = solidColor(style <= 132 ? theme.tx1 : theme.dk1) || solidColor(theme.dk1) || '#000000';
  const axis = modern ? tint(inkBase,.75) : '#536171';
  const major = modern ? axis : '#d4dee7';
  const minor = modern && style > 132 ? tint(inkBase,style <= 140 ? .5 : .9) : '#839b9f';
  const smallFont = modern ? '10pt sans-serif' : '11px sans-serif';
  context.font = smallFont;
  context.textAlign = 'right';
  const grid = object(appearance.minorGridlines);
  if (appearance.minorGridlines && !grid.hidden) {
    const color = stringValue(grid.color);
    const substep = numeric(scale.minorStep) > 0 ? numeric(scale.minorStep) : tickStep/2;
    const secondary = logarithmic ? [
      ...(logTicks[0] === undefined ? [base**Math.floor(log(min))] : [logTicks[0]/base]),
      ...logTicks,
    ].flatMap(power => Array.from({length: Math.min(12,Math.ceil(base)-2)}, (_, index) => power*(index+2)))
      : chartTicks(min,max,substep);
    context.save();
    context.strokeStyle = /^[0-9a-f]{6}$/iu.test(color) ? '#'+color : minor;
    context.setLineDash(grid.dash === 'solid' ? [] : [1,3]);
    context.beginPath();
    for (const value of secondary) {
      if (value <= min || value >= max || ticks.some(tick => Math.abs(mapY(value)-mapY(tick)) < .5)) continue;
      const y = mapY(value);
      context.moveTo(left,y); context.lineTo(right,y);
    }
    context.stroke();
    context.restore();
  }
  for (const value of ticks) {
    const y = mapY(value);
    if (appearance.majorHorizontal) {
      context.strokeStyle = major;
      context.beginPath(); context.moveTo(left,y); context.lineTo(right,y); context.stroke();
    }
    if (!appearance.hideValue) {
      context.strokeStyle = axis;
      context.fillStyle = '#536171';
      context.beginPath(); context.moveTo(left-3,y); context.lineTo(left,y); context.stroke();
      context.fillText(Number(value.toPrecision(4)).toString(),left - 5,y + 3);
    }
  }
  context.save();
  for (const [key,shift] of [['majorVertical',0],['minorVertical',.5]] as const) if (appearance[key]) {
    context.strokeStyle = shift ? minor : major;
    context.setLineDash(shift ? [1,3] : []);
    context.beginPath();
    for (let i=0; i<columns; i++) {
      const x=mapX(i+shift);
      context.moveTo(x,top); context.lineTo(x,bottom);
    }
    context.stroke();
  }
  context.restore();
  context.strokeStyle=axis;
  context.beginPath();
  if (!appearance.hideValue) { context.moveTo(left,top); context.lineTo(left,bottom) }
  if (!appearance.hideCategory) {
    context.moveTo(left,bottom); context.lineTo(right,bottom);
    for (let i=0;i<columns;i++) { context.moveTo(mapX(i),bottom);context.lineTo(mapX(i),bottom+3) }
  }
  context.stroke();
  // Register both axes behind the data. The category axis tolerance must
  // not cover zero-valued points and horizontal segments on the baseline.
  if (!appearance.hideCategory) scene?.push({ target: { kind: 'axis', axis: 'category' }, box: { x: left, y: bottom, width: right - left, height: 20 } });
  if (!appearance.hideValue) scene?.push({ target: { kind: 'axis', axis: 'value' }, box: { x: left - 37, y: top - 5, width: 37, height: bottom - top + 10 } });
  const labels: { x: number; y: number; text: string; max: number; align: CanvasTextAlign; layout: unknown; target?: ChartElement }[] = [];
  const pointRegions: ChartRegion[] = [];
  const barWidth = Math.min(65,step * .76 / series.length);
  context.save();
  context.beginPath(); context.rect(left,top,right-left,bottom-top); context.clip();
  if (linePlot) chartConnections(context,series,appearance,mapX,mapY,step,mapY(logarithmic ? min : Math.max(min,Math.min(max,0))));
  for (const [i,item] of series.entries()) {
    const dominant = models.find(model => model.index === item.index);
    const descriptors = object(item.labelExtensions);
    const defaults = object(descriptors.group);
    const labelsByIndex = new Map(records(descriptors.points).map(entry => [entry.index,entry]));
    const cachedLabels = new Map(records(object(descriptors.range).points).map(point => [point.index,point.value]));
    context.strokeStyle = ink(i);
    context.lineWidth = 2;
    const boxes: ChartBox[] = [];
    if (linePlot) seriesLine(context,item,(dominant?.smooth ?? appearance.smooth) === true,plot,mapX,mapY,scene);
    for (const [index,value] of item.values.entries()) {
      if (item.missing?.has(index)) continue;
      const y = mapY(value);
      const zero = mapY(logarithmic ? min : Math.max(0,min));
      const x = mapX(index) + (linePlot ? 0 : (i - (series.length-1)/2) * barWidth);
      const indices: readonly unknown[] | undefined = !item.blanks.size && isList(dominant?.indices) ? dominant.indices : undefined;
      const original = indices?.[index];
      const pointIndex = typeof original === "number" ? original : index;
      const override = object(dominant?.pointColors)[pointIndex] ?? object(dominant?.pointPaints)[pointIndex]
        ?? (value < 0 ? dominant?.negativePaint : undefined);
      const paint = object(override ?? dominant?.fillPaint);
      context.globalAlpha = 1 - Math.max(0,Math.min(100,numeric(paint.transparency))) / 100;
      context.fillStyle = solidColor(override) || fill(i,zero,y);
      let region: ChartBox;
      if (linePlot) {
        const marker = { ...object(dominant?.marker), ...object(object(dominant?.pointMarkers)[pointIndex]) };
        const radius = typeof marker.size === 'number' ? Math.max(2,Math.min(72,marker.size))/2 : 3;
        markerPath(context,x,y,radius,stringValue(marker.symbol) || 'circle');
        region = { x: x - radius, y: y - radius, width: radius * 2, height: radius * 2 };
      } else {
        region = { x: x - barWidth / 2, y: Math.min(y, zero), width: barWidth, height: Math.abs(zero - y) };
        context.fillRect(region.x, region.y, region.width, region.height);
      }
      context.globalAlpha = 1;
      if (scene && !item.blanks.has(index)) {
        const box = chartBoxIntersection(region, plot);
        if (box) {
          boxes.push(box);
          pointRegions.push({ target: { kind: 'point', seriesIndex: item.index, pointIndex }, box,
            label: item.labels[index] ? item.label + ' · ' + item.labels[index] : item.label });
        }
      }
      // xForSave is the downlevel materialization of a shared label. It
      // must not mask the series default or duplicate the cached range field.
      const extension = labelsByIndex.get(pointIndex);
      const inherited = extension?.forSave === true;
      const point = inherited ? undefined : records(dominant?.points).find(label => label.index === pointIndex);
      if (!appearance.labels && !dominant?.labels && !point) continue;
      const options = { ...object(appearance.labels), ...object(dominant?.labels), ...point };
      if (options.hidden) continue;
      const showRange = inherited ? defaults.showRange : extension?.showRange ?? defaults.showRange;
      const fromRange = showRange ? stringValue(cachedLabels.get(pointIndex)) : '';
      const separator = typeof options.separator === 'string' ? options.separator : ', ';
      const content = stringValue(point?.text) || stringValue(defaults.text) || [
        options.showSeries && item.label, options.showCategory && item.labels[index], options.showValue && chartLabelValue(value, options.numberFormat),
      ].filter(Boolean).join(separator);
      const text = fromRange && content !== fromRange ? [fromRange,content].filter(Boolean).join(separator) : content;
      if (!text) continue;
      const where = stringValue(options.position);
      const middle = linePlot || where !== 'ctr' ? y : (y+zero)/2;
      const down = !linePlot && value < 0;
      const targetY = where === 'inBase' ? zero + (down ? 13 : -5) : where === 'inEnd' ? y + (down ? -6 : 13)
        : where === 'b' || where === 'outEnd' && down ? y+14 : ['outEnd','t'].includes(where) ? y-6 : middle + 3;
      const align = where === 'l' ? 'right' : where === 'r' ? 'left' : 'center';
      const max = linePlot ? Math.max(34,step / series.length-3) : Math.max(12,barWidth-3);
      labels.push({ x:x+(where === 'l' ? -6 : where === 'r' ? 6 : 0),y:targetY,text,max,align,
        layout: point?.layout, ...(!(item.blanks.has(index)) && { target: { kind: 'label', seriesIndex: item.index, pointIndex } }) });
    }
    if (scene) addChartSeriesRegion(scene, item.index, item.label, boxes);
  }
  paintChartStatistics(context,stats,mapX,mapY,ink,linePlot?0:barWidth,left,top);
  if (scene) scene.push(...pointRegions);
  context.restore();
  context.font = smallFont;
  context.fillStyle = '#28323c';
  for (const label of labels) {
    context.textAlign = label.align;
    const lines = label.text.split('\n');
    const natural = scene || label.layout ? chartBoxUnion(lines.map((line, index) =>
      chartTextBox(context, line, label.x, label.y - (lines.length - 1 - index) * 12, label.max))) : undefined;
    const located = natural && chartManualPosition(natural, label.layout);
    const dx = located ? located.x - natural.x : 0, dy = located ? located.y - natural.y : 0;
    lines.forEach((line,i) => context.fillText(line,label.x + dx,label.y + dy-(lines.length-1-i)*12,label.max));
    if (scene && label.target && natural && located) scene.push({ target: label.target, box: { ...natural, ...located }, label: label.text, movable: true });
  }
  context.fillStyle = '#536171';
  context.textAlign = 'center';
  if (appearance.dataTable) {
    paintDataTable(context,table,series,left,bottom+7,step,rowHeight,ink);
  } else if (!appearance.hideCategory) series[0]?.labels.forEach((label,index) => {
    if (index % Math.max(1,Math.ceil(45/step)) === 0) context.fillText(label,mapX(index),bottom+16,Math.max(23,step-2));
  });
  context.fillStyle = '#28323c';
  context.font = 'bold 12px sans-serif';
  const titleLayouts = object(appearance.axisTitleLayouts);
  if (titleX) {
    const box = chartTextAtLayout(context, titleX, (left + right) / 2, bottom + (appearance.dataTable ? tableSpace + 13 : 34),
      right - left, titleLayouts.category, Boolean(scene));
    if (box) scene?.push({ target: { kind: 'axis-title', axis: 'category' }, box, label: titleX, movable: true });
  }
  if (titleY) {
    const x = Math.max(13,left-43), y = (top+bottom)/2;
    const text = scene || titleLayouts.value ? chartTextBox(context, titleY, 0, 0, bottom - top) : undefined;
    const natural = text && { x: x + text.y, y: y - text.x - text.width, width: text.height, height: text.width };
    const point = natural && chartManualPosition(natural, titleLayouts.value);
    context.save();
    context.translate(x + (point ? point.x - natural.x : 0), y + (point ? point.y - natural.y : 0));
    context.rotate(-Math.PI/2);
    context.fillText(titleY,0,0,bottom-top);
    context.restore();
    if (natural && point) scene?.push({ target: { kind: 'axis-title', axis: 'value' }, box: { ...natural, ...point }, label: titleY, movable: true });
  }
  if (!position) return;
  context.font = smallFont;
  const lengths = series.map(item => Math.min(111,context.measureText(item.label).width)+21);
  let xLegend = sideLegend ? (leftLegend ? 15 : width - 122)
    : (width-lengths.reduce((sum,value) => sum+value,0))/2;
  const legendEntries = series.map((item, i) => {
    const y = sideLegend ? (position === 'tr' ? top + 8 : (top+bottom)/2 - (series.length-1)*8) + i*16
      : position === 't' ? 52 : height-12;
    const entry = { x: xLegend, y, item };
    if (!sideLegend) xLegend += itemAt(lengths, i);
    return entry;
  });
  const legendBox = chartBoxUnion(legendEntries.map(({ x, y }, i) => ({ x, y: y - 11, width: itemAt(lengths, i), height: 15 })));
  const location = legendBox && chartManualPosition(legendBox, legend.layout);
  const dx = location ? location.x - legendBox.x : 0, dy = location ? location.y - legendBox.y : 0;
  for (const [i, entry] of legendEntries.entries()) {
    const x = entry.x + dx, y = entry.y + dy;
    context.fillStyle = fill(i,y+3,y-7);
    context.fillRect(x,y-7,11,9);
    context.fillStyle = '#28323c';
    context.textAlign = 'left';
    context.fillText(entry.item.label,x+15,y+1,110);
  }
  if (legendBox && location) scene?.push({ target: { kind: 'legend' }, box: { ...legendBox, ...location }, movable: true });
}
