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
import { omitUndefined, optionalField, itemAt, isList, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { ChartElement } from '@mokrew/document/drawing/slide-chart-scene';
import { SelectionHistory } from '@mokrew/document/ui/selection-history';
import { slideTargets } from './slide-canvas-controls.js';
import type { SlideNavigationEdit } from './slide-navigation.js';
import { slideTableRange } from './slide-table-selection.js';
import type { SlideTextRange } from './slide-text-drafts.js';
import type { SlideEditorCursor } from './slide-editor-host.js';

type SlideThumbnailSelection = { ids: readonly string[]; pivot?: string; focused?: string };
export type SlideNativeSelection = { slideId: string; ids: string[]; cell?: string; cellEnd?: string; chart?: ChartElement;
  range?: SlideTextRange; thumbnails?: SlideThumbnailSelection };

type ObjectSelection = Pick<SlideNativeSelection, 'ids' | 'cell' | 'cellEnd' | 'chart'>;
type SelectionHost = {
  focusedSlideThumbnail(): string | undefined;
  setSlideSelection(ids: string[], surface: Element, cell?: string, end?: string, chart?: ChartElement): void;
  scheduleRibbon(): void;
  syncThumbnails(focus?: string): void;
};

function availableSlideSelection(page: Fields, selection: ObjectSelection, includeHidden = false) {
  const visible = new Set<Fields>();
  const targets = new Map<string, Fields>();
  for (const { shape, parent } of slideTargets(list(page.elements))) {
    if ((!includeHidden && shape.hidden === true) || obj(shape.locks).noSelect === true || (parent && !visible.has(parent))) continue;
    visible.add(shape);
    if (typeof shape.id === 'string') targets.set(shape.id, shape);
  }
  const ids = selection.ids.filter(id => targets.has(id));
  const owner = ids.length === 1 ? targets.get(itemAt(ids, 0)) : undefined;
  const cell = selection.cell && owner?.type === 'table' && list(owner.rows).some(row => list(row.cells).some(cell =>
    cell.id === selection.cell && !cell.horizontalMerge && !cell.verticalMerge)) ? selection.cell : undefined;
  const cellEnd = slideTableRange(owner, cell, selection.cellEnd) ? selection.cellEnd : undefined;
  let chart = owner?.type === 'chart' ? selection.chart : undefined;
  const appearance = obj(owner?.chartAppearance);
  if (chart?.seriesIndex !== undefined && isList(appearance.hiddenSeries) && appearance.hiddenSeries.includes(chart.seriesIndex))
    chart = { kind: 'plot' };
  if (chart?.kind === 'legend' && !appearance.legend && !owner?.legend || chart?.kind === 'title' && appearance.titlePresent === false)
    chart = { kind: 'area' };
  return { ids, cell, cellEnd, chart };
}

export function createSlideSelection(cursor: SlideEditorCursor, host: SelectionHost) {
  const { documentRoot, currentSlide, currentSlideSurface, currentSlideInlineEditor, thumbnails } = cursor;
  const { focusedSlideThumbnail, setSlideSelection, scheduleRibbon } = host;
  const pages = new Map<string, ObjectSelection>();
  const history = new SelectionHistory<SlideNativeSelection>();

  function remember(pageId: string, prior: ObjectSelection = omitUndefined({
    ids: cursor.shapes, cell: cursor.cell, cellEnd: cursor.cellEnd, chart: cursor.chart,
  })): void {
    if (pageId && prior.ids.length) pages.set(pageId, omitUndefined({ ids: [...prior.ids], cell: prior.cell, cellEnd: prior.cellEnd, chart: prior.chart }));
    else pages.delete(pageId);
  }

  function recall(page: Fields) {
    const prior = pages.get(text(page.id));
    return prior && availableSlideSelection(page, prior);
  }

  function capture(focusThumbnails = false): SlideNativeSelection | undefined {
    const page = currentSlide();
    const slideId = text(page.id);
    if (!slideId) return;
    const available = new Set(slideTargets(list(page.elements)).map(({ shape }) => text(shape.id)));
    const { shapes: shapeIds, cell: slideCell, cellEnd: slideCellEnd, chart: slideChartElement } = cursor;
    const slideTextRange = cursor.range;
    const ids = shapeIds.filter(id => available.has(id));
    const range = slideTextRange?.slideId === slideId && ids.includes(slideTextRange.shapeId) && slideTextRange.cellId === slideCell
      ? { ...slideTextRange } : undefined;
    return omitUndefined({ slideId, ids, cell: ids.length === 1 ? slideCell : undefined, cellEnd: ids.length === 1 ? slideCellEnd : undefined,
      chart: ids.length === 1 ? slideChartElement : undefined, range,
      thumbnails: { ids: [...thumbnails.ids], ...optionalField('pivot', thumbnails.pivot),
        ...optionalField('focused', focusThumbnails ? slideId : focusedSlideThumbnail()) } });
  }
  function restoreSlideThumbnails(selection: SlideThumbnailSelection): void {
    const available = new Set(list(cursor.presentation.slides).map(page => text(page.id)));
    thumbnails.ids.clear();
    for (const id of selection.ids) if (available.has(id)) thumbnails.ids.add(id);
    if (selection.pivot && available.has(selection.pivot)) thumbnails.pivot = selection.pivot;
    else delete thumbnails.pivot;
    host.syncThumbnails(selection.focused);
  }
  function finishNavigation(intent: SlideNavigationEdit, prior: SlideThumbnailSelection | undefined, before?: ReadonlySet<unknown>): void {
    const pages = list(cursor.presentation.slides).map(page => text(page.id));
    const inserted = before ? pages.filter(page => !before.has(page)) : [];
    let active: string | undefined;
    let selected: readonly string[];
    switch (intent.kind) {
      case 'insert':
        active = inserted[0];
        selected = inserted;
        break;
      case 'copy':
        active = inserted[intent.slideIds.indexOf(intent.active)] ?? inserted[0];
        selected = inserted;
        break;
      case 'move':
        active = intent.active;
        selected = intent.slideIds;
        break;
      case 'delete':
        active = pages.includes(intent.active) ? intent.active : pages[Math.min(intent.position, pages.length - 1)];
        selected = active ? [active] : [];
        break;
      case 'retain':
        active = intent.active;
        selected = prior?.ids ?? [];
        break;
    }
    if (!active) return;
    jump(active);
    restoreSlideThumbnails({ ids: selected, pivot: active, focused: active });
  }
  function jump(slideId: string): HTMLElement | undefined {
    const index = list(cursor.presentation.slides).findIndex(item => item.id === slideId);
    if (index < 0) return;
    if (cursor.slide !== index) cursor.openPage(index + 1);
    return documentRoot.querySelector<HTMLElement>(`.slide-surface[data-document-page="${index + 1}"]`) ?? undefined;
  }
  function restore(selection: SlideNativeSelection, reveal = false): boolean {
    const surface = jump(selection.slideId);
    if (!surface) return false;
    const shapes = new Map(slideTargets(list(currentSlide().elements)).map(({ shape }) => [text(shape.id), shape]));
    const ids = selection.ids.filter(id => shapes.has(id));
    const cell = selection.cell && surface.querySelector(`[data-slide-cell="${CSS.escape(selection.cell)}"]`) ? selection.cell : undefined;
    setSlideSelection(ids, surface, cell, cell ? selection.cellEnd : undefined,
      ids.length === 1 && shapes.get(itemAt(ids, 0))?.type === 'chart' ? selection.chart : undefined);
    const range = selection.range;
    if (range && ids.includes(range.shapeId) && range.cellId === cell) {
      const shape = shapes.get(range.shapeId);
      const content = cell ? list(shape?.rows).flatMap(row => list(row.cells)).find(item => item.id === cell) : shape;
      const maximum = text(content?.text).length;
      cursor.range = { ...range, start: Math.min(maximum, range.start), end: Math.min(maximum, range.end) };
      paintText();
      scheduleRibbon();
    }
    if (selection.thumbnails) restoreSlideThumbnails(selection.thumbnails);
    const lastId = ids.at(-1);
    if (reveal && lastId !== undefined) {
      const choice = cursor.selectionChoice;
      requestAnimationFrame(() => {
        if (cursor.lifetime.aborted || choice !== cursor.selectionChoice || surface !== currentSlideSurface()) return;
        const target = surface.querySelector<HTMLElement>(cell ? `[data-slide-cell="${CSS.escape(cell)}"]`
          : `[data-slide-shape="${CSS.escape(lastId)}"]`);
        if (!target) return;
        const object = target.getBoundingClientRect();
        const viewport = documentRoot.getBoundingClientRect();
        const x = object.right <= viewport.left ? object.left - viewport.left - 12
          : object.left >= viewport.right ? object.right - viewport.right + 12 : 0;
        const y = object.bottom <= viewport.top ? object.top - viewport.top - 12
          : object.top >= viewport.bottom ? object.bottom - viewport.bottom + 12 : 0;
        if (x || y) documentRoot.scrollBy(x, y);
      });
    }
    return true;
  }
  function paintText(): void {
    if (!CSS.highlights) return;
    const selected = cursor.range;
    const shape = selected && documentRoot.querySelector(`.slide-surface[data-document-page="${cursor.slide + 1}"] [data-slide-shape="${CSS.escape(selected.shapeId)}"]`);
    const box = selected?.cellId ? shape?.querySelector('[data-slide-cell="' + CSS.escape(selected.cellId) + '"]')
      : shape?.querySelector(':scope > .slide-text-box');
    if (!selected || selected.end <= selected.start || !box || selected.slideId !== currentSlide().id
      || currentSlideInlineEditor(selected.shapeId, selected.cellId)?.root === window.document.activeElement) {
      CSS.highlights.delete('office-slide-selection');
      return;
    }
    const ranges: Range[] = [];
    for (const span of box.querySelectorAll<HTMLElement>('[data-slide-text-offset]')) {
      let offset = Number(span.dataset.slideTextOffset);
      if (!Number.isFinite(offset)) continue;
      const walker = window.document.createTreeWalker(span, NodeFilter.SHOW_TEXT);
      for (let content = walker.nextNode(); content instanceof Text; content = walker.nextNode()) {
        const start = Math.max(0, selected.start - offset);
        const end = Math.min(content.length, selected.end - offset);
        offset += content.length;
        if (end <= start) continue;
        const range = window.document.createRange();
        range.setStart(content, start);
        range.setEnd(content, end);
        ranges.push(range);
      }
    }
    if (ranges.length) CSS.highlights.set('office-slide-selection', new Highlight(...ranges));
    else CSS.highlights.delete('office-slide-selection');
  }

  return { history, capture, remember, recall, restore, finishNavigation, jump, paintText, available: availableSlideSelection };
}
