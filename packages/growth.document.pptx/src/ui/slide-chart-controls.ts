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
import { optionalField, object, records } from '@mokrew/contracts/field-values';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import { renderOfficeChart } from '@mokrew/document/ui/office-chart';
import { chartElementKey, chartHit, chartRegion, chartSize } from '@mokrew/document/drawing/slide-chart-scene';
import type { ChartElement, ChartPoint, ChartRegion, ChartScene } from '@mokrew/document/drawing/slide-chart-scene';
import { slideGestureReadout } from './slide-canvas-coordinates.js';
import { suppressSlideGestureClick } from './slide-canvas-controls.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type ChartSelection = {
  active: () => boolean;
  allowed: (event: MouseEvent) => boolean;
  current: () => ChartElement | undefined;
  select: (element?: ChartElement) => void;
  commit: (target: ChartElement, position: ChartPoint) => Promise<void>;
};
const svgNamespace = 'http://www.w3.org/2000/svg';

const chartCaptions: Record<ChartElement['kind'], Caption> = {
  area: ['图表区', 'Chart area'], plot: ['绘图区', 'Plot area'], title: ['图表标题', 'Chart title'],
  legend: ['图例', 'Legend'], axis: ['坐标轴', 'Axis'], 'axis-title': ['坐标轴标题', 'Axis title'],
  series: ['数据系列', 'Data series'], point: ['数据点', 'Data point'], label: ['数据标签', 'Data label'],
};

export function chartElementCaption(app: Workbench, target: ChartElement, name?: string): string {
  const axis = target.axis === 'category' ? ['分类轴', 'Category axis'] as const
    : target.axis === 'value' ? ['数值轴', 'Value axis'] as const : ['次坐标轴', 'Secondary axis'] as const;
  const label = officeLabel(app, target.kind === 'axis' ? axis : chartCaptions[target.kind]);
  return name ? label + ' · ' + name : label;
}

function parentElement(target: ChartElement): ChartElement | undefined {
  switch (target.kind) {
    case 'label': return { kind: 'point', ...optionalField('seriesIndex', target.seriesIndex), ...optionalField('pointIndex', target.pointIndex) };
    case 'point': return { kind: 'series', ...optionalField('seriesIndex', target.seriesIndex) };
    case 'series':
    case 'axis': return { kind: 'plot' };
    case 'axis-title': return { kind: 'axis', ...optionalField('axis', target.axis) };
    case 'legend':
    case 'title':
    case 'plot': return { kind: 'area' };
    default: return undefined;
  }
}

function withChartPosition(chart: Fields, target: ChartElement, position: ChartPoint): Fields {
  const appearance = object(chart.chartAppearance);
  const move = (value: unknown) => ({ ...object(value), xMode: 'edge', yMode: 'edge', ...position });
  type Layout = ReturnType<typeof move>;
  let next: { titleLayout: Layout } | { legend: { layout: Layout } }
    | { axisTitleLayouts: {category: Layout} | {value: Layout} } | { series: Fields[] };
  switch (target.kind) {
    case 'title':
      next = { titleLayout: move(appearance.titleLayout) };
      break;
    case 'legend': {
      const legend = object(appearance.legend);
      next = { legend: { ...legend, layout: move(legend.layout) } };
      break;
    }
    case 'axis-title': {
      const axes = object(appearance.axisTitleLayouts), axis = target.axis;
      if (!axis) return chart;
      next = { axisTitleLayouts: axis === 'category'
        ? { ...axes, category: move(axes.category) } : { ...axes, value: move(axes.value) } };
      break;
    }
    case 'label':
      next = { series: records(appearance.series).map(series => {
        if (series.index !== target.seriesIndex) return series;
        const points = records(series.points);
        const old = points.find(point => point.index === target.pointIndex);
        const point = { ...old, index: target.pointIndex, layout: move(old?.layout) };
        return { ...series, points: old ? points.map(item => item === old ? point : item) : [...points, point] };
      }) };
      break;
    default: return chart;
  }
  return { ...chart, chartAppearance: { ...appearance, ...next } };
}

export function mountSlideChartControls(app: Workbench, node: HTMLElement, surface: HTMLElement, chart: Fields, theme: Fields,
  signal: AbortSignal, selection: ChartSelection): { sync(): void; entries(): ChartScene } {
  const scene: ChartScene = [];
  const canvas = renderOfficeChart(chart, theme, scene);
  const frame = node.ownerDocument.createElementNS(svgNamespace, 'svg');
  frame.classList.add('office-slide-chart-selection');
  frame.setAttribute('viewBox', '0 0 ' + chartSize.width + ' ' + chartSize.height);
  frame.setAttribute('preserveAspectRatio', 'none');
  frame.setAttribute('aria-hidden', 'true');
  node.append(canvas, frame);
  const screen = () => {
    const matrix = frame.getScreenCTM();
    const inverse = matrix?.inverse();
    return inverse && Number.isFinite(inverse.a) ? inverse : undefined;
  };
  function sync(): void {
    const active = selection.active();
    frame.replaceChildren();
    const target = active ? selection.current() : undefined;
    const region = target && chartRegion(scene, target);
    if (!region) {
      delete node.dataset.slideChartElement;
      delete node.dataset.slideChartTarget;
      return;
    }
    node.dataset.slideChartElement = region.target.kind;
    node.dataset.slideChartTarget = chartElementKey(region.target);
    const { box, shape } = region;
    if (shape && 'center' in shape) {
      const outline = node.ownerDocument.createElementNS(svgNamespace, 'path');
      const { center, radius, start, end } = shape;
      const from = [center.x + Math.cos(start) * radius, center.y + Math.sin(start) * radius];
      const to = [center.x + Math.cos(end) * radius, center.y + Math.sin(end) * radius];
      const arc = end - start;
      const path = arc >= 2 * Math.PI - .000001
        ? `M ${center.x - radius} ${center.y} a ${radius} ${radius} 0 1 0 ${2 * radius} 0 a ${radius} ${radius} 0 1 0 ${-2 * radius} 0`
        : `M ${center.x} ${center.y} L ${from.join(' ')} A ${radius} ${radius} 0 ${arc > Math.PI ? 1 : 0} 1 ${to.join(' ')} Z`;
      outline.setAttribute('d', path);
      frame.append(outline);
    } else {
      const outline = node.ownerDocument.createElementNS(svgNamespace, 'rect');
      const values = { ...box, width: Math.max(3, box.width), height: Math.max(3, box.height) };
      for (const [name, value] of Object.entries(values)) outline.setAttribute(name, String(value));
      frame.append(outline);
    }
    const inverse = region.movable && screen();
    if (!inverse) return;
    const rx = 3 * Math.hypot(inverse.a, inverse.c), ry = 3 * Math.hypot(inverse.b, inverse.d);
    for (const x of [box.x, box.x + box.width]) for (const y of [box.y, box.y + box.height]) {
      const point = node.ownerDocument.createElementNS(svgNamespace, 'ellipse');
      for (const [name, value] of Object.entries({ cx: x, cy: y, rx, ry })) point.setAttribute(name, String(value));
      frame.append(point);
    }
  }

  const regionAt = (event: MouseEvent, inverse: DOMMatrix) => {
    const point = new DOMPoint(event.clientX, event.clientY).matrixTransform(inverse);
    return chartHit(scene, point, { x: 4 * Math.hypot(inverse.a, inverse.c), y: 4 * Math.hypot(inverse.b, inverse.d) });
  };
  const ordinary = (event: MouseEvent) => !event.ctrlKey && !event.metaKey && !event.shiftKey && selection.allowed(event);
  const focus = (region: ChartRegion) => {
    const { target } = region;
    const current = selection.current();
    const next = !selection.active() && (target.kind === 'point' || target.kind === 'series')
      ? { kind: 'area' as const } : target.kind === 'point'
      && (!current || current.seriesIndex !== target.seriesIndex || current.kind !== 'series' && current.kind !== 'point')
      ? { kind: 'series' as const, ...optionalField('seriesIndex', target.seriesIndex) } : target;
    selection.select(next);
    node.focus({ preventScroll: true });
    sync();
  };
  let pending = false;
  canvas.addEventListener('pointermove', event => {
    const inverse = !event.buttons && ordinary(event) ? screen() : undefined;
    const region = inverse && regionAt(event, inverse);
    canvas.style.cursor = region?.movable ? 'move' : '';
    canvas.title = region && region.target.kind !== 'area' ? chartElementCaption(app, region.target, region.label) : '';
  }, { signal });
  canvas.addEventListener('contextmenu',event=>{
    const inverse = !pending && selection.allowed(event) ? screen() : undefined;
    const region = inverse && regionAt(event,inverse);
    if (region) focus(region);
  },{signal});
  canvas.addEventListener('pointerdown', start => {
    if (start.button !== 0 || !ordinary(start)) return;
    const inverse = screen();
    const region = inverse && regionAt(start, inverse);
    if (!inverse || !region) return;
    start.stopPropagation();
    start.preventDefault();
    if (pending) return;
    focus(region);
    if (!region.movable) return;
    const origin = new DOMPoint(start.clientX, start.clientY).matrixTransform(inverse);
    const { box, target } = region;
    const coordinates = (event: PointerEvent) => {
      const pointer = new DOMPoint(event.clientX, event.clientY).matrixTransform(inverse);
      const x = Math.max(0, Math.min(chartSize.width - box.width, box.x + pointer.x - origin.x));
      const y = Math.max(0, Math.min(chartSize.height - box.height, box.y + pointer.y - origin.y));
      return { x: Math.round(x / chartSize.width * 1e7) / 1e7, y: Math.round(y / chartSize.height * 1e7) / 1e7 };
    };
    const readout = slideGestureReadout(surface);
    const label = chartElementCaption(app, target);
    const paint = (source: Fields) => {
      renderOfficeChart(source, theme, scene, canvas);
      sync();
    };
    let moved = false;
    trackPointer(start, signal, (event, preview) => {
      if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
      moved = true;
      preview(() => {
        const position = coordinates(event);
        paint(withChartPosition(chart, target, position));
        frame.dataset.slideChartDragging = '';
        readout.show(label + ' · ' + (position.x * 100).toFixed(1) + '% × ' + (position.y * 100).toFixed(1) + '%', event);
      });
    }, finish => {
      readout.remove();
      delete frame.dataset.slideChartDragging;
      if (!moved) return;
      if (start.isTrusted) suppressSlideGestureClick(start.pointerId);
      if (!finish || !selection.active() || !ordinary(finish)) { if (!signal.aborted) paint(chart); return }
      const position = coordinates(finish);
      paint(withChartPosition(chart, target, position));
      pending = true;
      app.act(async () => {
        try { await selection.commit(target, position) }
        finally {
          pending = false;
          if (!signal.aborted) paint(chart);
        }
      });
    });
  }, { signal });
  canvas.addEventListener('click', event => {
    if (!ordinary(event) || !event.detail) return;
    event.stopPropagation();
  }, { signal });
  node.addEventListener('keydown', event => {
    if (event.target !== node || !selection.active() || event.isComposing) return;
    const target = selection.current();
    if (!target) return;
    if (event.key === 'Escape') {
      let parent = parentElement(target);
      while (parent && !chartRegion(scene, parent)) parent = parentElement(parent);
      selection.select(parent);
      sync();
    } else if (event.ctrlKey || event.metaKey || event.altKey
      || !['Delete', 'Backspace', 'ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight'].includes(event.key)) return;
    event.preventDefault();
    event.stopPropagation();
  }, { signal });
  const resize = new ResizeObserver(sync);
  resize.observe(canvas);
  signal.addEventListener('abort', () => resize.disconnect(), { once: true });
  return { sync, entries: () => scene };
}
