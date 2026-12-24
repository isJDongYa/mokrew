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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PageMode = 'continuous' | 'single';

export const continuousPageInset = 20;

export function pageMode(key: string, initial: PageMode = 'continuous'): PageMode {
  const value = localStorage.getItem(key);
  return value === 'single' || value === 'continuous' ? value : initial;
}

export function pageNumber(value: number, count: number): number {
  return Math.min(Math.max(1, count), Math.max(1, Math.floor(value) || 1));
}

export function createPageControls(app: Workbench, count: number, navigate: (page: number) => void,
  changeMode: (mode: PageMode) => void, label = app.tr('page'), turn = (page: number, step: number) => page + step,
  options:{restoreInvalidPage?:boolean;invalidPage?:()=>void}={}) {
  let current = 1;
  const bar = element('div', 'page-controls');
  const field = input(label, '1', 'number');
  field.min = '1';
  field.max = String(count);
  const previous = button(app.tr('previousPage'), () => navigate(turn(current, -1)), 'chevron-left');
  const next = button(app.tr('nextPage'), () => navigate(turn(current, 1)), 'chevron-right');
  const continuous = button(app.tr('continuousPages'), () => changeMode('continuous'), 'rows-3');
  const single = button(app.tr('singlePage'), () => changeMode('single'), 'scan');
  const modes = element('div', 'page-mode-controls');
  modes.setAttribute('role', 'group');
  modes.setAttribute('aria-label', app.tr('pageView'));
  modes.append(continuous, single);
  bar.append(previous, field, element('span', 'pdf-total', '/ ' + count), next, modes);
  field.addEventListener('change', () => {
    const parsed=Number(field.value);
    if (options.restoreInvalidPage && (!Number.isSafeInteger(parsed) || parsed<1 || parsed>count)) {
      field.value=String(current);
      options.invalidPage?.();
      return;
    }
    const page = pageNumber(parsed, count);
    field.value = String(page);
    navigate(page);
  });
  field.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); field.blur() }
  });
  return {
    bar, modes,
    update(page: number, mode?: PageMode) {
      current = page;
      if (document.activeElement !== field) field.value = String(page);
      previous.disabled = turn(page, -1) < 1;
      next.disabled = turn(page, 1) > count;
      continuous.setAttribute('aria-pressed', String(mode === 'continuous'));
      single.setAttribute('aria-pressed', String(mode === 'single'));
    },
  };
}

export function bindPageKeys(viewport: HTMLElement, getPage: () => number, count: number,
  navigate: (page: number) => void, signal: AbortSignal, turn = (page: number, step: number) => page + step, horizontal = false): void {
  viewport.tabIndex = 0;
  viewport.addEventListener('keydown', event => {
    if (event.isComposing || event.ctrlKey || event.metaKey || event.altKey || event.shiftKey
      || event.target instanceof Element && event.target.closest('input, select, textarea, button, [contenteditable]')) return;
    const key = horizontal && event.key === 'ArrowLeft' ? 'PageUp' : horizontal && event.key === 'ArrowRight' ? 'PageDown' : event.key;
    const page = { Home: 1, End: count, PageUp: turn(getPage(), -1), PageDown: turn(getPage(), 1) }[key];
    if (page === undefined) return;
    event.preventDefault();
    if (page >= 1 && page <= count) navigate(page);
  }, { signal });
}

export type ZoomChoice = number | 'width' | 'page' | 'text';
export function mountZoomControls(app: Workbench, toolbar: HTMLElement, storage: string, apply: (scale: number) => void, initial = 100, slider = false,
  {min,max} = {min:25,max:300}) {
  let scale = Math.min(max, Math.max(min, Number(localStorage.getItem(storage)) || initial));
  const tools = element('div', 'page-controls zoom-controls');
  const field = input(app.tr('zoomLevel'));
  field.dataset.zoom = '';
  const range = slider ? input(app.tr('zoomLevel'), '', 'range') : undefined;
  if (range) {
    range.min = String(min);
    range.max = String(max);
    range.className = 'worksheet-zoom-slider';
    range.oninput = () => change(range.valueAsNumber);
  }
  const out = button(app.tr('zoomOut'), () => change(scale - 10), 'minus');
  const into = button(app.tr('zoomIn'), () => change(scale + 10), 'plus');
  const reset = button(app.tr('actualSize'), () => change(100), 'ratio');
  function change(value: number): void {
    if (Number.isFinite(value) && value > 0) scale = Math.round(Math.min(max, Math.max(min, value)));
    field.value = scale + '%';
    if (range) range.value = String(scale);
    out.disabled = scale === min;
    into.disabled = scale === max;
    localStorage.setItem(storage, String(scale));
    apply(scale / 100);
  }
  field.addEventListener('change', () => change(Number(field.value.replace(/\s*%$/u, ''))));
  field.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); field.blur() }
  });
  tools.append(out, field, ...(range ? [range] : []), into, reset);
  toolbar.append(tools);
  change(scale);
  return tools;
}

export type PageStackOptions = {
  initial: number;
  modeKey: string;
  signal: AbortSignal;
  select: (page: number) => void;
};

// Keep programmatic jumps separate from a user's next scroll. The caller
// owns page layout and supplies the actual bounds of a visible page.
export function trackPageScroll(viewport: HTMLElement, pages: readonly HTMLElement[], signal: AbortSignal, options: {
  continuous(): boolean;
  select(index: number): void;
  bounds?(page: HTMLElement): DOMRect;
  beforeMeasure?(): void;
  afterScroll?(): void;
}) {
  const count = pages.length;
  for (const [index, page] of pages.entries()) page.dataset.documentPage = String(index + 1);
  const visiblePage = options.bounds ?? ((page: HTMLElement) => page.getBoundingClientRect());
  let scrollTarget: number | undefined;
  let pendingScroll = 0;
  const mark = () => { scrollTarget = viewport.scrollTop };
  const atTarget = () => scrollTarget !== undefined && Math.abs(viewport.scrollTop - scrollTarget) < 1;
  function position(page: HTMLElement): number {
    return viewport.scrollTop + visiblePage(page).top - viewport.getBoundingClientRect().top;
  }
  function atEnd(): boolean {
    return viewport.scrollHeight > viewport.clientHeight && viewport.scrollTop + viewport.clientHeight >= viewport.scrollHeight - 1;
  }
  function pageAtViewport(): number {
    if (atEnd()) return count;
    let low = 0;
    let high = count - 1;
    const edge = viewport.getBoundingClientRect().top + continuousPageInset;
    while (low < high) {
      const middle = Math.ceil((low + high) / 2);
      if (visiblePage(itemAt(pages, middle)).top <= edge) low = middle;
      else high = middle - 1;
    }
    return low + 1;
  }

  function jump(index: number, offset: number, inset?: number): void {
    const target = pages[index - 1];
    if (target) {
      viewport.scrollTop = offset || options.continuous()
        ? position(target) - 8 + target.getBoundingClientRect().height * offset
        : inset !== undefined ? position(target) - inset : 0;
    }
    mark();
  }

  function keepSelection(index: number, change: (offset: number) => void): void {
    const selection = viewport.ownerDocument.getSelection();
    const selectedText = selection?.anchorNode && selection.focusNode && viewport.contains(selection.anchorNode) && viewport.contains(selection.focusNode)
      ? { anchor: selection.anchorNode, anchorOffset: selection.anchorOffset, focus: selection.focusNode, focusOffset: selection.focusOffset }
      : undefined;
    const selected = pages[index - 1];
    const offset = selected ? Math.max(0, (viewport.scrollTop - position(selected) + 8)
      / Math.max(1, selected.getBoundingClientRect().height)) : 0;
    change(offset);
    if (selection && selectedText && viewport.contains(selectedText.anchor) && viewport.contains(selectedText.focus)) {
      selection.setBaseAndExtent(selectedText.anchor, selectedText.anchorOffset, selectedText.focus, selectedText.focusOffset);
    }
  }

  viewport.addEventListener('scroll', () => {
    if (pendingScroll || !count || (!options.continuous() && !options.afterScroll)) return;
    pendingScroll = requestAnimationFrame(() => {
      pendingScroll = 0;
      if (options.continuous()) {
        options.beforeMeasure?.();
        const ignore = atTarget();
        scrollTarget = undefined;
        if (!ignore) options.select(pageAtViewport());
      }
      options.afterScroll?.();
    });
  }, { signal, passive: true });
  signal.addEventListener('abort', () => cancelAnimationFrame(pendingScroll), { once: true });
  return { position, jump, atEnd, atTarget, pageAtViewport, keepSelection, mark };
}

export type ZoomPoint = { x: number; y: number };
type Zoom = ZoomChoice | 'natural';
export type PageZoomControls = {
  tools: HTMLElement;
  field: HTMLInputElement;
  slider: HTMLInputElement;
  smaller: HTMLButtonElement;
  larger: HTMLButtonElement;
  read(): { mode: Zoom; scale: number };
  preview(value: ZoomChoice): number;
  change(value: ZoomChoice, point?: ZoomPoint): void;
};

type ZoomSetup = {
  controlsClass: string;
  sliderClass: string;
  label: string;
  maxPercent: number;
  initial: 'natural' | 'width';
  textPadding?(): number;
  watchFit?: boolean;
  connect(controls: PageZoomControls): {
    extraField?: HTMLInputElement;
    sync?(percent: number): void;
    reset?(): void;
  };
};

export function mountPageZoom(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement, storage: string,
  dimensions: () => { width: number; height: number; gap?: number; inset?: number },
  apply: (scale: number, point?: ZoomPoint) => void, signal: AbortSignal, options: ZoomSetup) {
  const { maxPercent } = options;
  const saved = localStorage.getItem(storage);
  const savedNumber = Number(saved);
  let mode: Zoom = saved === 'page' || saved === 'width' || (options.textPadding && saved === 'text') ? saved
    : savedNumber >= 10 && savedNumber <= maxPercent ? savedNumber : options.initial;
  let scale = 1;
  const tools = element('div', 'page-controls ' + options.controlsClass);
  const field = input(app.tr('zoomLevel'));
  field.dataset.zoom = '';
  const slider = input(options.label, '100', 'range');
  slider.min = '10';
  slider.max = String(maxPercent);
  slider.step = '1';
  slider.classList.add(options.sliderClass);
  slider.addEventListener('input', () => change(slider.valueAsNumber));
  const smaller = button(app.tr('zoomOut'), () => change(scale * 100 - 10), 'minus');
  const larger = button(app.tr('zoomIn'), () => change(scale * 100 + 10), 'plus');
  const width = button(app.tr('fitWidth'), () => change('width'), 'move-horizontal');
  const page = button(app.tr('fitPage'), () => change('page'), 'maximize-2');
  const actual = button(app.tr('actualSize'), () => change(100), 'ratio');
  tools.append(width, page, actual);
  toolbar.append(tools);
  const binding = options.connect({
    tools, field, slider, smaller, larger, change,
    read: () => ({ mode, scale }),
    preview: next => Math.round(scaleFor(next) * 100),
  });
  const fields = binding.extraField ? [field, binding.extraField] : [field];

  function scaleFor(mode:Zoom): number {
    const style = getComputedStyle(viewport);
    const size = dimensions();
    const usable = (available: number, start: string, end: string) => Math.max(24, available - (parseFloat(start) || 0) - (parseFloat(end) || 0));
    const inset = 2 * (size.inset ?? 0);
    const fitWidth = Math.max(24, usable(viewport.clientWidth, style.paddingLeft, style.paddingRight) - (size.gap ?? 0) - inset) / size.width;
    const fitHeight = Math.max(24, usable(viewport.clientHeight, style.paddingTop, style.paddingBottom) - inset) / size.height;
    const contentWidth = mode === 'text' ? Math.max(1, size.width - (options.textPadding?.() ?? 0)) : size.width;
    return mode==='text' ? fitWidth*size.width/contentWidth : mode === 'width' ? fitWidth : mode === 'page' ? Math.min(fitWidth, fitHeight)
      : mode === 'natural' ? Math.min(1, fitWidth) : mode / 100;
  }

  function resize(point?: ZoomPoint): void {
    if (!viewport.clientWidth || !viewport.clientHeight || signal.aborted) return;
    scale = scaleFor(mode);
    apply(scale, point);
    if (mode==='text') viewport.scrollLeft=Math.max(0,(viewport.scrollWidth-viewport.clientWidth)/2);
    const displayed = Math.round(scale * 100) + '%';
    for (const control of fields) if (document.activeElement !== control) control.value = displayed;
    slider.value = String(Math.round(scale * 100));
    slider.setAttribute('aria-valuetext', displayed);
    width.setAttribute('aria-pressed', String(mode === 'width'));
    page.setAttribute('aria-pressed', String(mode === 'page'));
    actual.setAttribute('aria-pressed', String(mode === 100));
    smaller.disabled = scale <= .1;
    larger.disabled = scale >= maxPercent/100;
    binding.sync?.(Math.round(scale * 100));
  }
  let readerFitFrame = 0;
  function change(next: ZoomChoice, point?: ZoomPoint): void {
    if (!point) binding.reset?.();
    if (typeof next !== 'number' || Number.isFinite(next) && next > 0) {
      mode = typeof next === 'number' ? Math.max(10, Math.min(maxPercent, next)) : next;
      localStorage.setItem(storage, String(mode));
    }
    if (readerFitFrame) {
      cancelAnimationFrame(readerFitFrame);
      readerFitFrame = 0;
    }
    if (options.watchFit && (next === 'width' || next === 'page')) {
      // A reader can fit in a narrow Dock, then return to its previous
      // wide size before ResizeObserver samples the intermediate layout.
      const { clientWidth, clientHeight } = viewport;
      readerFitFrame = requestAnimationFrame(() => {
        readerFitFrame = 0;
        if (clientWidth !== viewport.clientWidth || clientHeight !== viewport.clientHeight) resize();
      });
    }
    resize(point);
    for (const control of fields) control.value = Math.round(scale * 100) + '%';
  }
  for (const control of fields) {
    control.addEventListener('change', () => change(Number(control.value.replace(/\s*%$/u, ''))));
    control.addEventListener('keydown', event => {
      if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); control.blur() }
    });
  }
  const observer = new ResizeObserver(() => resize());
  observer.observe(viewport);
  signal.addEventListener('abort', () => {
    observer.disconnect();
    if (readerFitFrame) cancelAnimationFrame(readerFitFrame);
  }, { once: true });
  resize();
  return () => resize();
}
