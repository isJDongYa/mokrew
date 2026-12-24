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
import { element } from '@mokrew/workbench/ui/elements';
import { officeChartSize, type OfficeChartRegion } from './word-chart-render.js';
import type { Caption } from '@mokrew/workbench/ui/values';

export type WordChartPartOptions = {
  signal: AbortSignal;
  label: (caption: Caption) => string;
  moveLegend?: (position: 'left' | 'right' | 'top' | 'bottom') => void;
};

const captions: Record<OfficeChartRegion['kind'], Caption> = {
  plot: ['绘图区', 'Plot area'], title: ['图表标题', 'Chart title'], axis: ['坐标轴', 'Axis'],
  legend: ['图例', 'Legend'], series: ['数据系列', 'Data series'], point: ['数据点', 'Data point'],
};

export function bindWordChartParts(frame: HTMLElement, regions: OfficeChartRegion[], options: WordChartPartOptions): void {
  const { width, height } = officeChartSize;
  const outline = element('span', 'word-chart-part-outline');
  outline.hidden = true;
  frame.append(outline);
  const byId = new Map(regions.map(region => [region.id, region]));
  let active: OfficeChartRegion | undefined;
  let wasSelected = false;
  let skipClick = false;
  let move: { pointer: number; x: number; y: number; running: boolean } | undefined;
  const geometry = () => {
    const box = frame.getBoundingClientRect();
    const scale = Math.min(box.width / width, box.height / height) || 1;
    return { box, scale, left: (box.width - width * scale) / 2, top: (box.height - height * scale) / 2 };
  };
  const readPoint = (event: MouseEvent) => {
    const { box, left, top, scale } = geometry();
    return { x: (event.clientX - box.left - left) / scale, y: (event.clientY - box.top - top) / scale };
  };
  function includes(region: OfficeChartRegion, x: number, y: number): boolean {
    const sector = region.sector;
    if (sector) {
      const dx = x - sector.centerX, dy = y - sector.centerY;
      const angle = Math.atan2(dy, dx);
      return Math.hypot(dx, dy) <= sector.radius && ([angle, angle + Math.PI * 2]
        .some(at => at >= sector.start && at <= sector.end));
    }
    return x >= region.x && x <= region.x + region.width && y >= region.y && y <= region.y + region.height;
  }
  const paint = (region = active, left = region?.x, top = region?.y) => {
    if (!region || left === undefined || top === undefined) { outline.hidden = true; return }
    const area = geometry();
    if (!area.box.width || !area.box.height) { outline.hidden = true; return }
    outline.hidden = false;
    outline.dataset.wordChartPart = region.id;
    outline.setAttribute('aria-label', [options.label(captions[region.kind]), region.name].filter(Boolean).join(' · '));
    Object.assign(outline.style, { left: (area.left + left * area.scale) / area.box.width * 100 + '%',
      top: (area.top + top * area.scale) / area.box.height * 100 + '%',
      width: region.width * area.scale / area.box.width * 100 + '%', height: region.height * area.scale / area.box.height * 100 + '%' });
  };
  const settle = () => {
    const pointer = move?.pointer;
    if (move?.running) skipClick = true;
    move = undefined;
    if (pointer !== undefined && frame.hasPointerCapture(pointer)) frame.releasePointerCapture(pointer);
    delete outline.dataset.wordChartDrag;
    paint();
  };
  const observer = new ResizeObserver(() => { if (!move?.running) paint() });
  observer.observe(frame);
  const selection = new MutationObserver(() => {
    if (!frame.hasAttribute('data-selected')) {
      active = undefined;
      settle();
    }
  });
  selection.observe(frame, { attributes: true, attributeFilter: ['data-selected'] });
  options.signal.addEventListener('abort', () => { observer.disconnect(); selection.disconnect(); settle() }, { once: true });
  const { signal } = options;
  frame.addEventListener('pointerdown', event => {
    wasSelected = frame.hasAttribute('data-selected');
    skipClick = false;
    if (!wasSelected || event.button !== 0 || event.pointerType === 'touch' || active?.kind !== 'legend' || !options.moveLegend) return;
    const { x, y } = readPoint(event);
    if (includes(active, x, y)) {
      event.preventDefault();
      event.stopPropagation();
      move = { pointer: event.pointerId, x, y, running: false };
    }
  }, { signal });
  frame.addEventListener('click', event => {
    if (event.defaultPrevented || event.button !== 0 || skipClick || !frame.hasAttribute('data-selected')) return;
    frame.focus({ preventScroll: true });
    if (!wasSelected) return;
    const { x, y } = readPoint(event);
    const stack = regions.filter(region => includes(region, x, y));
    const target = stack.find(region => region.kind === 'point') ?? stack.find(region => region.kind !== 'series' && region.kind !== 'plot')
      ?? stack.find(region => region.kind === 'series') ?? stack.find(region => region.kind === 'plot');
    if (!target) { active = undefined; paint(); return }
    const path = [target];
    let current = target;
    while (current.parent) {
      const parent = byId.get(current.parent);
      if (!parent) break;
      path.unshift(parent);
      current = parent;
    }
    const depth = path.findIndex(region => region === active);
    active = path[Math.min(path.length - 1, depth + 1)];
    paint();
  }, { signal });
  frame.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || !active) return;
    event.preventDefault();
    event.stopPropagation();
    if (move?.running) { settle(); return }
    active = active.parent ? byId.get(active.parent) : undefined;
    paint();
  }, { signal });
  window.addEventListener('pointermove', event => {
    if (move?.pointer !== event.pointerId || active?.kind !== 'legend') return;
    const at = readPoint(event);
    const dx = at.x - move.x, dy = at.y - move.y;
    if (!move.running) {
      if (Math.hypot(dx, dy) * geometry().scale < 4) return;
      move.running = true;
      frame.setPointerCapture(event.pointerId);
    }
    event.preventDefault();
    event.stopPropagation();
    outline.dataset.wordChartDrag = '';
    paint(active, Math.min(width - active.width, Math.max(0, active.x + dx)),
      Math.min(height - active.height, Math.max(0, active.y + dy)));
  }, { capture: true, signal });
  window.addEventListener('pointerup', event => {
    if (move?.pointer !== event.pointerId) return;
    const running = move.running;
    const at = readPoint(event);
    settle();
    if (!running) return;
    skipClick = true;
    event.preventDefault();
    event.stopPropagation();
    const x = at.x / width - .5, y = at.y / height - .5;
    if (Math.abs(x) > .5 || Math.abs(y) > .5) return;
    const position = Math.abs(x) > Math.abs(y) ? x < 0 ? 'left' : 'right' : y < 0 ? 'top' : 'bottom';
    options.moveLegend?.(position);
  }, { capture: true, signal });
  frame.addEventListener('lostpointercapture', settle, { signal });
  frame.addEventListener('pointercancel', settle, { signal });
  window.addEventListener('blur', settle, { signal });
}
