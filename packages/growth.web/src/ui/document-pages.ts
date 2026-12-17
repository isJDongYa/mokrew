import { button, element, input } from './dom.js';
import type { Workbench } from './web.js';
import { bindWordZoom } from './word-zoom.js';
import { officeLabel } from './office-ribbon.js';

export type PageMode = 'continuous' | 'single';

const continuousPageInset = 20;

export function pageMode(key: string, initial: PageMode = 'continuous'): PageMode {
  const value = localStorage.getItem(key);
  return value === 'single' || value === 'continuous' ? value : initial;
}

export function pageNumber(value: number, count: number): number {
  return Math.min(Math.max(1, count), Math.max(1, Math.floor(value) || 1));
}

export function createPageControls(app: Workbench, count: number, navigate: (page: number) => void,
  changeMode: (mode: PageMode) => void, label = app.tr('page'), turn = (page: number, step: number) => page + step) {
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
    const page = pageNumber(Number(field.value), count);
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

type PageListOptions = {
  initial: number;
  modeKey: string;
  signal: AbortSignal;
  select: (page: number) => void;
  label?: string;
  defaultMode?: PageMode;
  slideSize?: { width: number; height: number };
  papers?: readonly { width: number; height: number; label?: string }[];
  paperZoomToolbar?: HTMLElement;
  populate?: (index: number, signal: AbortSignal) => void | Promise<void>;
  cancelObsoletePages?: boolean;
  rememberSlideViewport?: boolean;
};

type SlideViewport = { slideId: string; x: number; y: number };

function storedSlideViewport(key: string | undefined): SlideViewport | undefined {
  if (!key) return;
  try {
    const anchor = JSON.parse(localStorage.getItem(key) ?? 'null') as SlideViewport | null;
    if (anchor && typeof anchor.slideId === 'string' && Number.isFinite(anchor.x) && Number.isFinite(anchor.y)) return anchor;
  } catch { /* Use the initial page for a damaged view preference. */ }
}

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

function mountPageZoom(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement, storage: string,
  dimensions: () => { width: number; height: number; gap?: number }, apply: (scale: number) => void,
  signal: AbortSignal, paperStack?: HTMLElement, setPaperMode?:(mode:'single'|'spread')=>void) {
  const paper = Boolean(paperStack);
  type Zoom = 'width' | 'page' | 'text' | 'natural' | number;
  const saved = localStorage.getItem(storage);
  const savedNumber = Number(saved);
  let mode: Zoom = saved === 'page' || saved === 'width' || (paper && saved === 'text') ? saved
    : savedNumber >= 10 && savedNumber <= 400 ? savedNumber : paper ? 'natural' : 'width';
  let scale = 1;
  let paperX = 0, paperY = 0;
  const tools = element('div', 'page-controls ' + (paper ? 'word-zoom-controls' : 'slide-zoom-controls'));
  const field = input(app.tr('zoomLevel'));
  field.dataset.zoom = '';
  const slider = paper ? input(app.language.startsWith('zh') ? '文档缩放滑杆' : 'Document zoom slider', '100', 'range') : undefined;
  if (slider) {
    slider.min = '10';
    slider.max = '400';
    slider.step = '1';
    slider.classList.add('word-zoom-slider');
    slider.addEventListener('input', () => change(slider.valueAsNumber));
  }
  const smaller = button(app.tr('zoomOut'), () => change(scale * 100 - 10), 'minus');
  const larger = button(app.tr('zoomIn'), () => change(scale * 100 + 10), 'plus');
  const width = button(app.tr('fitWidth'), () => change('width'), 'move-horizontal');
  const page = button(app.tr('fitPage'), () => change('page'), 'maximize-2');
  const actual = button(app.tr('actualSize'), () => change(100), 'ratio');
  tools.append(smaller, field, ...(slider ? [slider] : []), larger, width, page, actual);
  toolbar.append(tools);

  function resize(): void {
    if (!viewport.clientWidth || !viewport.clientHeight || signal.aborted) return;
    const style = getComputedStyle(viewport);
    const size = dimensions();
    const usable = (available: number, start: string, end: string) => Math.max(24, available - (parseFloat(start) || 0) - (parseFloat(end) || 0));
    const fitWidth = Math.max(24, usable(viewport.clientWidth, style.paddingLeft, style.paddingRight) - (size.gap ?? 0)) / size.width;
    const fitHeight = usable(viewport.clientHeight, style.paddingTop, style.paddingBottom) / size.height;
    const first = mode==='text' ? paperStack?.querySelector<HTMLElement>('.office-page') : null;
    const padding = first && getComputedStyle(first);
    const contentWidth = Math.max(1, size.width - (padding ? (parseFloat(padding.paddingLeft)||0)+(parseFloat(padding.paddingRight)||0) : 0));
    scale = mode==='text' ? fitWidth*size.width/contentWidth : mode === 'width' ? fitWidth : mode === 'page' ? Math.min(fitWidth, fitHeight)
      : mode === 'natural' ? Math.min(1, fitWidth) : mode / 100;
    apply(scale);
    if (mode==='text') viewport.scrollLeft=Math.max(0,(viewport.scrollWidth-viewport.clientWidth)/2);
    if (slider) {
      const percent = Math.round(scale * 100);
      slider.value = String(percent);
      slider.setAttribute('aria-valuetext', percent + '%');
    }
    if (document.activeElement !== field) field.value = Math.round(scale * 100) + '%';
    width.setAttribute('aria-pressed', String(mode === 'width'));
    page.setAttribute('aria-pressed', String(mode === 'page'));
    actual.setAttribute('aria-pressed', String(mode === 100));
    smaller.disabled = scale <= .1;
    larger.disabled = scale >= 4;
  }
  function change(next: Zoom, keepPaperAnchor = false): void {
    if (paperStack && !keepPaperAnchor) {
      paperX = paperY = 0;
      paperStack.style.removeProperty('translate');
    }
    if (typeof next !== 'number' || Number.isFinite(next) && next > 0) {
      mode = typeof next === 'number' ? Math.max(10, Math.min(400, next)) : next;
      localStorage.setItem(storage, String(mode));
    }
    resize();
    field.value = Math.round(scale * 100) + '%';
  }
  field.addEventListener('change', () => change(Number(field.value.replace(/\s*%$/u, ''))));
  field.addEventListener('keydown', event => {
    if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); field.blur() }
  });
  if (paperStack) bindWordZoom(toolbar, {
    read:()=>({ mode, percent:Math.round(scale*100) }),
    apply:(next,layout)=>{
      if (layout) setPaperMode?.(layout);
      change(next);
      if (layout) viewport.scrollTop=0;
    },
  },signal);
  function zoomAt(percent: number, point: { clientX: number; clientY: number }, target: EventTarget | null) {
    if (!paperStack) return;
    const page = (target instanceof Element ? target.closest<HTMLElement>('.office-page') : null)
      ?? viewport.querySelector<HTMLElement>('.office-page:not([hidden])');
    const before = page?.getBoundingClientRect();
    change(percent, true);
    if (!before || !page || !before.width || !before.height) return;
    const after = page.getBoundingClientRect();
    const x = (point.clientX - before.left) / before.width;
    const y = (point.clientY - before.top) / before.height;
    viewport.scrollBy({ left: after.left + after.width * x - point.clientX,
      top: after.top + after.height * y - point.clientY });
    // Centered paper has no scroll range on that axis. Keep the pointer anchor
    // by shifting the paper by the part of the requested scroll that was clamped.
    const placed = page.getBoundingClientRect();
    const remainderX = point.clientX - placed.left - placed.width * x;
    const remainderY = point.clientY - placed.top - placed.height * y;
    if (Math.abs(remainderX) > .5 || Math.abs(remainderY) > .5) {
      paperX += remainderX;
      paperY += remainderY;
      paperStack.style.translate = paperX + 'px ' + paperY + 'px';
    }
  }
  if (paperStack) {
    viewport.addEventListener('wheel', event => {
      if (event.shiftKey && !event.ctrlKey && !event.deltaX && event.deltaY && viewport.scrollWidth > viewport.clientWidth) {
        event.preventDefault();
        const unit = event.deltaMode === WheelEvent.DOM_DELTA_LINE ? 16
          : event.deltaMode === WheelEvent.DOM_DELTA_PAGE ? viewport.clientWidth : 1;
        viewport.scrollLeft += event.deltaY * unit;
        return;
      }
      if (!event.ctrlKey || !event.deltaY) return;
      event.preventDefault();
      const delta = event.deltaMode === WheelEvent.DOM_DELTA_LINE ? event.deltaY * 16 : event.deltaY;
      zoomAt(scale * 100 * Math.exp(-Math.max(-160, Math.min(160, delta)) / 600), event, event.target);
    }, { signal, passive: false });
    let distance = 0;
    const pinch = (event: TouchEvent) => {
      if (event.touches.length !== 2) { distance = 0; return }
      const first = event.touches[0]!, second = event.touches[1]!;
      const next = Math.hypot(first.clientX - second.clientX, first.clientY - second.clientY);
      if (next < 4) return;
      event.preventDefault();
      const center = { clientX: (first.clientX + second.clientX) / 2, clientY: (first.clientY + second.clientY) / 2 };
      const target = viewport.ownerDocument.elementFromPoint(center.clientX, center.clientY);
      if (distance) zoomAt(scale * 100 * next / distance, center, target);
      distance = next;
    };
    viewport.addEventListener('touchstart', pinch, { signal, passive: false });
    viewport.addEventListener('touchmove', pinch, { signal, passive: false });
    for (const type of ['touchend', 'touchcancel'] as const) viewport.addEventListener(type, () => { distance = 0 }, { signal });
  }
  const observer = new ResizeObserver(resize);
  observer.observe(viewport);
  signal.addEventListener('abort', () => observer.disconnect(), { once: true });
  resize();
  return resize;
}

export function mountDocumentPages(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement,
  pages: readonly HTMLElement[], options: PageListOptions) {
  const stack = element('div', 'document-pages');
  const count = pages.length;
  const viewportKey = options.rememberSlideViewport ? options.modeKey + ':viewport' : undefined;
  let storedViewport = storedSlideViewport(viewportKey);
  const restoredIndex = storedViewport ? pages.findIndex(page => page.dataset.slideId === storedViewport?.slideId) : -1;
  let restoreViewport = restoredIndex >= 0 ? storedViewport : undefined;
  let positionedSlides = false;
  let current = pageNumber(restoredIndex >= 0 ? restoredIndex + 1 : options.initial, count);
  let mode: PageMode | 'spread' = options.papers && localStorage.getItem(options.modeKey) === 'spread'
    ? 'spread' : pageMode(options.modeKey, options.defaultMode);
  const coverKey = options.modeKey + ':cover';
  let cover = localStorage.getItem(coverKey) === 'true';
  const whitespaceKey = options.modeKey + ':compact-whitespace';
  let trimPaper = Boolean(options.papers && localStorage.getItem(whitespaceKey) === 'true');
  let spreadRows: { node: HTMLElement; start: number; end: number; width: number; spacer?: HTMLElement; spacerWidth?: number }[] = [];
  let resizeZoom: (() => void) | undefined;
  const title = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const detail = options.papers ? element('span', 'word-page-label') : undefined;
  let pendingScroll = 0;
  let scrollTarget: number | undefined;
  for (const [index, page] of pages.entries()) page.dataset.documentPage = String(index + 1);
  if (options.papers) stack.dataset.wordPages = '';
  if (options.slideSize) stack.dataset.slidePages = '';

  const pending = new Set(options.populate ? pages : []);
  const renders = new Map<HTMLElement, { controller: AbortController; running: boolean }>();
  const observer = options.populate ? new IntersectionObserver(entries => {
    for (const entry of entries) if (entry.target instanceof HTMLElement) {
      const index = Number(entry.target.dataset.documentPage);
      if (!stack.contains(entry.target) || (options.slideSize && mode === 'single' && index !== current)) continue;
      if (entry.isIntersecting && !entry.target.hidden) populate(index);
      else if (options.cancelObsoletePages && index !== current) cancel(entry.target);
    }
  }, { root: viewport, rootMargin: '160px 0px' }) : undefined;
  arrange();
  viewport.append(stack);
  options.signal.addEventListener('abort', () => observer?.disconnect(), { once: true });
  function populate(index: number): void {
    const page = pages[index - 1];
    if (!page || !stack.contains(page) || !options.populate || options.signal.aborted || !pending.delete(page)) return;
    const controller = new AbortController();
    const render = { controller, running: true };
    renders.set(page, render);
    const signal = AbortSignal.any([options.signal, controller.signal]);
    const settled = () => {
      if (renders.get(page) !== render) return;
      render.running = false;
      if (!options.slideSize) renders.delete(page);
      observer?.unobserve(page);
    };
    void Promise.resolve(options.populate(index, signal)).then(settled, settled);
  }
  function cancel(page: HTMLElement, unmount = false): void {
    const render = renders.get(page);
    if (!render || (!unmount && !render.running)) return;
    renders.delete(page);
    render.controller.abort();
    page.replaceChildren();
    if (options.slideSize) {
      page.style.removeProperty('background');
      delete page.dataset.slideBackground;
      delete page.dataset.documentRevision;
    }
    pending.add(page);
  }
  function update(): void {
    controls.update(current, mode === 'spread' ? undefined : mode);
    spreadButton?.setAttribute('aria-pressed', String(mode === 'spread'));
    if (coverButton) {
      coverButton.hidden = mode !== 'spread';
      coverButton.setAttribute('aria-pressed', String(cover));
    }
    if (whitespace) {
      whitespace.hidden = mode !== 'continuous';
      whitespace.setAttribute('aria-pressed', String(trimPaper));
    }
    if (detail) {
      const label = options.papers?.[current - 1]?.label ?? '';
      detail.textContent = label;
      const pageField=controls.bar.querySelector<HTMLInputElement>('input[type=number]');
      if (pageField) {
        const physical=title('实际页序','Physical page')+' '+current+' / '+count;
        pageField.title=label && label!==String(current) ? physical+' · '+title('文档页码','Document page label')+' '+label : physical;
        pageField.setAttribute('aria-description',pageField.title);
      }
      detail.hidden = !label || label === String(current);
      detail.setAttribute('aria-label', title('文档编号 ', 'Document page label ') + label);
    }
    options.select(current);
    if (options.cancelObsoletePages) for (const [page, render] of renders) {
      const distance = Math.abs(Number(page.dataset.documentPage) - current);
      if (render.running && distance > (mode === 'single' ? 0 : 2)) cancel(page);
    }
    populate(current);
  }
  function visiblePage(page: HTMLElement): DOMRect {
    const rect = page.getBoundingClientRect();
    if (!trimPaper || mode !== 'continuous' || viewport.hasAttribute('data-word-story-editing')) return rect;
    const style = getComputedStyle(page);
    const zoom = rect.width / Math.max(1, page.offsetWidth);
    const top = Math.max(0, (parseFloat(style.paddingTop) || 0) - 4) * zoom;
    const bottom = Math.max(0, (parseFloat(style.paddingBottom) || 0) - 4) * zoom;
    return new DOMRect(rect.left, rect.top + top, rect.width, Math.max(1, rect.height - top - bottom));
  }
  function position(page: HTMLElement): number {
    return viewport.scrollTop + visiblePage(page).top - viewport.getBoundingClientRect().top;
  }
  function atEnd(): boolean {
    return viewport.scrollHeight > viewport.clientHeight && viewport.scrollTop + viewport.clientHeight >= viewport.scrollHeight - 1;
  }
  function observeMountedPages(): void {
    for (const page of pending) if (stack.contains(page)) observer?.observe(page);
  }
  function arrangeSlides(): void {
    const active = pages[current - 1];
    if (mode === 'single') {
      for (const mounted of Array.from(stack.children)) {
        if (mounted === active || !(mounted instanceof HTMLElement)) continue;
        if (mounted.contains(viewport.ownerDocument.activeElement)) viewport.focus({ preventScroll: true });
        observer?.unobserve(mounted);
        cancel(mounted, true);
        mounted.remove();
      }
      if (active && active.parentElement !== stack) stack.append(active);
      if (active && pending.has(active)) observer?.observe(active);
      return;
    }
    if (stack.childElementCount !== count) {
      if (active?.parentElement === stack) {
        stack.prepend(...pages.slice(0, current - 1));
        stack.append(...pages.slice(current));
      } else stack.replaceChildren(...pages);
    }
    observeMountedPages();
  }
  function arrange(): void {
    spreadRows = [];
    stack.toggleAttribute('data-word-trim-whitespace', trimPaper && mode === 'continuous');
    if (options.slideSize) { arrangeSlides(); return }
    if (mode !== 'spread' || !options.papers) {
      stack.replaceChildren(...pages);
      observeMountedPages();
      return;
    }
    const fragment = document.createDocumentFragment();
    for (let index = 0; index < count;) {
      const first = cover && index === 0;
      const end = Math.min(count, index + (first ? 1 : 2));
      const members = pages.slice(index, end);
      const node = element('div', 'document-spread');
      const spacer = members.length === 1 ? element('div', 'document-spread-spacer') : undefined;
      const spacerWidth = spacer ? options.papers[index]?.width ?? 1 : 0;
      if (first && spacer) node.append(spacer);
      node.append(...members);
      if (!first && spacer) node.append(spacer);
      const width = options.papers.slice(index, end).reduce((total, paper) => total + paper.width, spacerWidth);
      spreadRows.push({ node, start: index + 1, end, width, spacer, spacerWidth });
      fragment.append(node);
      index = end;
    }
    stack.replaceChildren(fragment);
    observeMountedPages();
  }
  function turn(page: number, step: number): number {
    if (mode !== 'spread') return page + step;
    const index = spreadRows.findIndex(row => page >= row.start && page <= row.end);
    return spreadRows[index + step]?.start ?? (step < 0 ? 0 : count + 1);
  }
  function pageAtViewport(): number {
    if (atEnd()) return count;
    let low = 0;
    let high = count - 1;
    const edge = viewport.getBoundingClientRect().top + continuousPageInset;
    while (low < high) {
      const middle = Math.ceil((low + high) / 2);
      if (visiblePage(pages[middle]!).top <= edge) low = middle;
      else high = middle - 1;
    }
    return low + 1;
  }
  function relayout(change: () => void): void {
    const end = mode === 'continuous' && atEnd();
    const atJump = scrollTarget !== undefined && Math.abs(viewport.scrollTop - scrollTarget) < 1;
    const index = mode !== 'continuous' || atJump ? current : pageAtViewport();
    const page = pages[index - 1];
    const base = page ? position(page) - 8 : 0;
    const offset = (viewport.scrollTop - base) / Math.max(1, page ? visiblePage(page).height : 1);
    change();
    if (end) {
      current = count;
      viewport.scrollTop = viewport.scrollHeight;
    } else if (page) {
      current = index;
      viewport.scrollTop = position(page) - 8 + visiblePage(page).height * offset;
    }
    scrollTarget = viewport.scrollTop;
    update();
  }
  function viewportPoint(): { x: number; y: number } {
    const frame = viewport.getBoundingClientRect();
    return {
      x: frame.left + viewport.clientLeft + viewport.clientWidth / 2,
      y: viewportKey && mode === 'continuous' ? frame.top + continuousPageInset
        : frame.top + viewport.clientTop + viewport.clientHeight / 2,
    };
  }
  function rememberViewport(): void {
    if (!viewportKey || !positionedSlides || !viewport.clientWidth || !viewport.clientHeight) return;
    const page = pages[current - 1];
    const slideId = page?.dataset.slideId;
    const bounds = page?.getBoundingClientRect();
    if (!slideId || !bounds?.width || !bounds.height) return;
    const point = viewportPoint();
    const anchor = { slideId, x: (point.x - bounds.left) / bounds.width, y: (point.y - bounds.top) / bounds.height };
    if (anchor.slideId === storedViewport?.slideId && anchor.x === storedViewport.x && anchor.y === storedViewport.y) return;
    storedViewport = anchor;
    localStorage.setItem(viewportKey, JSON.stringify(anchor));
  }
  function resizeSlide(scale: number): void {
    const slide = pages[current - 1];
    const beforePoint = viewportPoint();
    const before = slide?.getBoundingClientRect();
    const fraction = (offset: number, size: number) => {
      const ratio = offset / Math.max(size, 1);
      // At the end of continuous view, the reference point can sit before the last slide.
      return viewportKey && positionedSlides ? ratio : Math.min(1, Math.max(0, ratio));
    };
    for (const page of pages) page.style.inlineSize = options.slideSize!.width * scale + 'px';
    if (slide && before) {
      const after = slide.getBoundingClientRect();
      const afterPoint = viewportPoint();
      const saved = restoreViewport?.slideId === slide.dataset.slideId ? restoreViewport : undefined;
      const x = saved?.x ?? fraction(beforePoint.x - before.left, before.width);
      const y = saved?.y ?? fraction(beforePoint.y - before.top, before.height);
      viewport.scrollLeft += after.left + x * after.width - afterPoint.x;
      if (saved || positionedSlides) viewport.scrollTop += after.top + y * after.height - afterPoint.y;
      else viewport.scrollTop = mode === 'continuous' ? position(slide) - 8 : 0;
    }
    positionedSlides = true;
    restoreViewport = undefined;
    scrollTarget = viewport.scrollTop;
    update();
    rememberViewport();
  }
  function jump(page: number, offset = 0): void {
    current = pageNumber(page, count);
    if (options.slideSize && mode === 'single') arrangeSlides();
    else if (mode === 'spread') for (const row of spreadRows) {
      const shown = current >= row.start && current <= row.end;
      row.node.hidden = !shown;
      for (const page of pages.slice(row.start - 1, row.end)) page.hidden = !shown;
    } else {
      for (const [index, page] of pages.entries()) page.hidden = mode === 'single' && index + 1 !== current;
    }
    const target = pages[current - 1];
    if (target) viewport.scrollTop = offset || mode === 'continuous'
      ? position(target) - 8 + target.getBoundingClientRect().height * offset : 0;
    scrollTarget = viewport.scrollTop;
    update();
    rememberViewport();
  }
  function setMode(next: PageMode | 'spread', nextCover = cover): void {
    if (mode === next && cover === nextCover) return;
    const selection = viewport.ownerDocument.getSelection();
    const selectedText = selection?.anchorNode && selection.focusNode && viewport.contains(selection.anchorNode) && viewport.contains(selection.focusNode)
      ? { anchor: selection.anchorNode, anchorOffset: selection.anchorOffset, focus: selection.focusNode, focusOffset: selection.focusOffset }
      : undefined;
    const selected = pages[current - 1];
    const offset = (options.papers || options.slideSize) && selected ? Math.max(0, (viewport.scrollTop - position(selected) + 8)
      / Math.max(1, selected.getBoundingClientRect().height)) : 0;
    const index = current;
    mode = next;
    cover = nextCover;
    localStorage.setItem(options.modeKey, mode);
    localStorage.setItem(coverKey, String(cover));
    arrange();
    jump(index, offset);
    resizeZoom?.();
    jump(index, offset);
    if (selection && selectedText && viewport.contains(selectedText.anchor) && viewport.contains(selectedText.focus)) {
      selection.setBaseAndExtent(selectedText.anchor, selectedText.anchorOffset, selectedText.focus, selectedText.focusOffset);
    }
  }
  const controls = createPageControls(app, count, jump, setMode, options.label, turn);
  const whitespace = options.papers ? button(title('折叠页间白边', 'Hide page whitespace'), toggleWhitespace, 'rows-3') : undefined;
  function toggleWhitespace(): void {
    if (mode !== 'continuous' || viewport.hasAttribute('data-word-story-editing')) return;
    relayout(() => {
      trimPaper = !trimPaper;
      stack.toggleAttribute('data-word-trim-whitespace', trimPaper);
      localStorage.setItem(whitespaceKey, String(trimPaper));
    });
  }
  if (whitespace) {
    controls.modes.append(whitespace);
    const isEdge = (event: MouseEvent) => {
      if (mode !== 'continuous' || viewport.hasAttribute('data-word-story-editing')
        || event.target instanceof Element && event.target.closest('button,input,select,a,[data-word-story],[data-word-picture]')) return false;
      const edge = [pages[current - 1], pages[current], pages[current - 2]].some(page => {
        if (!page) return false;
        const visible = visiblePage(page);
        return event.clientX >= visible.left && event.clientX <= visible.right
          && Math.min(Math.abs(event.clientY - visible.top), Math.abs(event.clientY - visible.bottom)) <= 8;
      });
      return edge;
    };
    stack.addEventListener('pointermove', event => {
      stack.toggleAttribute('data-word-whitespace-edge', !event.buttons && isEdge(event));
    }, { signal: options.signal });
    stack.addEventListener('pointerleave', () => stack.removeAttribute('data-word-whitespace-edge'), { signal: options.signal });
    stack.addEventListener('dblclick', event => {
      if (event.button !== 0 || !isEdge(event)) return;
      event.preventDefault();
      event.stopPropagation();
      toggleWhitespace();
    }, { signal: options.signal, capture: true });
  }
  const spreadButton = options.papers ? button(title('对页', 'Facing pages'), () => setMode('spread'), 'book-open') : undefined;
  const coverButton = options.papers ? button(title('独立封面', 'Separate cover'), () => setMode('spread', !cover), 'book') : undefined;
  if (spreadButton && coverButton) controls.modes.append(spreadButton, coverButton);
  if (detail) controls.bar.append(detail);
  toolbar.append(controls.bar);
  jump(current);
  const zoomKey = options.modeKey.replace(/:edit-mode$/u, ':mode');
  if (options.slideSize) {
    mountPageZoom(app, viewport, toolbar, zoomKey + ':slide-zoom', () => options.slideSize!, resizeSlide, options.signal);
  } else if (options.papers) {
    const papers = options.papers;
    const widest = papers.reduce((maximum, paper) => Math.max(maximum, paper.width), 1);
    const tallest = papers.reduce((maximum, paper) => Math.max(maximum, paper.height), 1);
    resizeZoom = mountPageZoom(app, viewport, options.paperZoomToolbar ?? toolbar, zoomKey + ':paper-zoom', () => ({
      width: mode === 'spread' ? spreadRows.reduce((maximum, row) => Math.max(maximum, row.width), 1) : widest,
      height: tallest, gap: mode === 'spread' ? 12 : 0,
    }), scale => relayout(() => {
      // CSS zoom rounds each inline and table row during layout. Reserve
      // the scaled sheet footprint but scale only its painted output.
      for (const [index, page] of pages.entries()) {
        const paper = papers[index]!;
        const paintedScale = scale * (Number(page.style.getPropertyValue('--word-device-scale')) || 1);
        page.style.setProperty('--word-page-zoom', String(scale));
        if (page.hasAttribute('data-document-page')) page.toggleAttribute('data-word-enlarged', scale > 1);
        page.style.setProperty('--word-scale-inline', (paintedScale - 1) * paper.width / 2 + 'px');
        page.style.setProperty('--word-scale-block', (paintedScale - 1) * paper.height + 'px');
      }
      for (const row of spreadRows) if (row.spacer) row.spacer.style.inlineSize = row.spacerWidth! * scale + 'px';
    }), options.signal, stack, next=>{
      // A caret can be on a later sheet than the one at the top of the viewport.
      const selection=viewport.ownerDocument.getSelection();
      const anchor=selection?.focusNode;
      const owner=anchor?.nodeType===1?anchor as Element:anchor?.parentElement;
      const page=owner?.closest<HTMLElement>('.office-page[data-document-page]');
      if (page && stack.contains(page)) current=Number(page.dataset.documentPage);
      setMode(next);
      jump(current);
    });
  } else {
    mountZoomControls(app, toolbar, zoomKey + ':zoom', scale => {
      stack.style.zoom = String(scale);
      stack.style.inlineSize = scale > 1 ? '100%' : '';
      jump(current);
    });
  }
  viewport.addEventListener('scroll', () => {
    if ((mode !== 'continuous' && !viewportKey) || pendingScroll || !count) return;
    pendingScroll = requestAnimationFrame(() => {
      pendingScroll = 0;
      if (mode === 'continuous') {
        const atTarget = scrollTarget !== undefined && Math.abs(viewport.scrollTop - scrollTarget) < 1;
        scrollTarget = undefined;
        if (!atTarget) {
          current = pageAtViewport();
          update();
        }
      }
      rememberViewport();
    });
  }, { signal: options.signal, passive: true });
  options.signal.addEventListener('abort', () => cancelAnimationFrame(pendingScroll), { once: true });
  bindPageKeys(viewport, () => current, count, jump, options.signal, turn, !!options.slideSize);
  return { jump, relayout, rememberViewport };
}
