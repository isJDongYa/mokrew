import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { pointerSurfaceDeactivated } from '@mokrew/workbench/ui/pointer-gesture';

export type PageMode = 'continuous' | 'single';

const continuousPageInset = 20;
const slideWorkspaceInset = 36;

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
export type PageZoom = {
  read: () => { mode: ZoomChoice | 'natural'; percent: number };
  preview:(mode: ZoomChoice)=>number;
  apply: (mode: ZoomChoice, layout?:'single'|'spread') => void;
};

type MountZoomStatus = (app: Workbench, tools: HTMLElement, toolbar: HTMLElement, entry: HTMLInputElement,
  slider: HTMLInputElement, smaller: HTMLButtonElement, larger: HTMLButtonElement, zoom: PageZoom, signal: AbortSignal) => (percent: number) => void;

type PageListOptions = {
  initial: number;
  modeKey: string;
  signal: AbortSignal;
  beforeSelect?: (previous: number) => void;
  select: (page: number) => void;
  label?: string;
  defaultMode?: PageMode;
  slideSize?: { width: number; height: number };
  paperZoomToolbar?: HTMLElement;
  populate?: (index: number, signal: AbortSignal) => void | Promise<void>;
  cancelObsoletePages?: boolean;
  rememberSlideViewport?: boolean;
  initialSlideViewport?: SlideViewport | null;
  slideWorkspace?: boolean;
  slideZoomTools?: HTMLElement;
} & ({ papers: readonly { width: number; height: number; label?: string }[]; mountZoomStatus: MountZoomStatus }
  | { papers?: undefined });

export type SlideViewport = { slideId: string; x: number; y: number };
type ZoomPoint = { x: number; y: number };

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
  dimensions: () => { width: number; height: number; gap?: number; inset?: number },
  apply: (scale: number, point?: ZoomPoint) => void, signal: AbortSignal, paperView?: { stack: HTMLElement; mountZoomStatus: MountZoomStatus },
  setPaperMode?:(mode:'single'|'spread')=>void, ribbon?: HTMLElement) {
  const paperStack = paperView?.stack;
  const paper = Boolean(paperView);
  const maxPercent=paper ? 500 : 400;
  type Zoom = 'width' | 'page' | 'text' | 'natural' | number;
  const saved = localStorage.getItem(storage);
  const savedNumber = Number(saved);
  let mode: Zoom = saved === 'page' || saved === 'width' || (paper && saved === 'text') ? saved
    : savedNumber >= 10 && savedNumber <= maxPercent ? savedNumber : paper ? 'natural' : 'width';
  let scale = 1;
  let paperX = 0, paperY = 0;
  const tools = element('div', 'page-controls ' + (paper ? 'word-zoom-controls' : 'slide-zoom-controls'));
  const field = input(app.tr('zoomLevel'));
  field.dataset.zoom = '';
  const slider = paper ? input(app.language.startsWith('zh') ? '文档缩放滑杆' : 'Document zoom slider', '100', 'range') : input(officeLabel(app, ['幻灯片缩放滑杆', 'Slide zoom slider']), '', 'range');
  if (slider) {
    slider.min = '10';
    slider.max = String(maxPercent);
    slider.step = '1';
    slider.classList.add(paper ? 'word-zoom-slider' : 'slide-zoom-slider');
    slider.addEventListener('input', () => change(slider.valueAsNumber));
  }
  const smaller = button(app.tr('zoomOut'), () => change(scale * 100 - 10), 'minus');
  const larger = button(app.tr('zoomIn'), () => change(scale * 100 + 10), 'plus');
  const width = button(app.tr('fitWidth'), () => change('width'), 'move-horizontal');
  const page = button(app.tr('fitPage'), () => change('page'), 'maximize-2');
  const actual = button(app.tr('actualSize'), () => change(100), 'ratio');
  if (!paper) tools.append(smaller,field,larger);
  tools.append(width,page,actual);
  let syncStatus:((percent:number)=>void)|undefined;
  const upper = ribbon ? input(officeLabel(app, ['显示比例', 'Zoom percentage'])) : undefined;
  const fit = ribbon ? button(officeLabel(app, ['适应窗口', 'Fit to window']), () => change('page'), 'maximize-2') : undefined;
  if (upper && fit) {
    upper.dataset.officeCommand = upper.getAttribute('aria-label')!;
    fit.dataset.officeCommand = fit.getAttribute('aria-label')!;
    const choices = button(officeLabel(app, ['显示比例选项', 'Zoom options']), () => {
      const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
      const presets = [400, 200, 100, 66, 50, 33].map(percent =>
        ({ value: String(percent), label: percent + '%' }));
      const current = String(Math.round(scale * 100));
      app.form(choices, [
        { id: 'mode', label: local('显示比例', 'Zoom'), value: mode === 'page' ? 'fit' : 'custom',
          options: [{ value: 'fit', label: local('最佳', 'Best fit') }, ...presets, { value: 'custom', label: local('自定义', 'Custom') }] },
        { id: 'percent', type: 'number', step: '1', label: local('百分比', 'Percent'), value: current },
      ], values => {
        if (signal.aborted) return;
        if (values.mode === 'fit') return change('page');
        const value = Number(values.mode === 'custom' ? values.percent : values.mode);
        if (!Number.isInteger(value) || value < 10 || value > 400) {
          throw new RangeError(local('请输入 10 到 400 之间的整数。', 'Enter a whole number from 10 to 400.'));
        }
        change(value);
      }, local('确定', 'OK'), undefined, { label: local('显示比例', 'Zoom'), restoreFocus: () => choices.focus() });
      const panel = document.querySelector('.form-popover form');
      const percent = panel?.querySelector('input');
      const select = panel?.querySelector('select');
      if (percent && select) {
        percent.addEventListener('input', () => { select.value = 'custom' });
        select.addEventListener('change', () => {
          if (select.value === 'fit') percent.value = '';
          else if (select.value !== 'custom') percent.value = select.value;
          else percent.focus();
        });
      }
    }, 'chevron-down');
    choices.dataset.officeCommand = choices.getAttribute('aria-label')!;
    choices.setAttribute('aria-haspopup', 'dialog');
    ribbon!.replaceChildren(upper, choices, fit);
  }
  const fields = upper ? [field, upper] : [field];
  if (!paper) {
    tools.append(slider);
    viewport.addEventListener('wheel', event => {
      if (event.defaultPrevented || !event.deltaY) return;
      if (event.ctrlKey) {
        event.preventDefault();
        const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? viewport.clientHeight : 1);
        const next = scale * 100 * Math.exp(-delta / 300);
        change(Math.max(10, Math.min(400, next)), { x: event.clientX, y: event.clientY });
      } else if (event.shiftKey && !event.deltaX) {
        event.preventDefault();
        const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? viewport.clientWidth : 1);
        viewport.scrollBy({ left: delta, behavior: 'instant' });
      }
    }, { signal, passive: false });
    let pinch: { center: ZoomPoint; distance: number } | undefined;
    const measure = (touches: TouchList) => {
      if (touches.length !== 2) return;
      const first = touches[0]!, second = touches[1]!;
      return { center: { x: (first.clientX + second.clientX) / 2, y: (first.clientY + second.clientY) / 2 },
        distance: Math.max(1, Math.hypot(first.clientX - second.clientX, first.clientY - second.clientY)) };
    };
    viewport.addEventListener('touchstart', event => {
      pinch = undefined;
      const touches = [...event.touches];
      const target = touches[0]?.target;
      const surface = target instanceof Element ? target.closest('[data-pointer-surface]') : undefined;
      if (!surface || touches.some(touch => !(touch.target instanceof Element) || !surface.contains(touch.target)
        || touch.target.closest('input, textarea, button, select, [contenteditable="true"]'))) return;
      pinch = measure(event.touches);
      if (!pinch) return;
      event.preventDefault();
      surface.dispatchEvent(new Event(pointerSurfaceDeactivated));
    }, { signal, passive: false });
    viewport.addEventListener('touchmove', event => {
      if (!pinch) return;
      const next = measure(event.touches);
      if (!next) return;
      event.preventDefault();
      change(scale * 100 * next.distance / pinch.distance, pinch.center);
      viewport.scrollBy({ left: pinch.center.x - next.center.x, top: pinch.center.y - next.center.y, behavior: 'instant' });
      pinch = next;
    }, { signal, passive: false });
    const endPinch = () => { pinch = undefined };
    viewport.addEventListener('touchend', endPinch, { signal });
    viewport.addEventListener('touchcancel', endPinch, { signal });
  }
  toolbar.append(tools);

  function scaleFor(mode:Zoom): number {
    const style = getComputedStyle(viewport);
    const size = dimensions();
    const usable = (available: number, start: string, end: string) => Math.max(24, available - (parseFloat(start) || 0) - (parseFloat(end) || 0));
    const inset = 2 * (size.inset ?? 0);
    const fitWidth = Math.max(24, usable(viewport.clientWidth, style.paddingLeft, style.paddingRight) - (size.gap ?? 0) - inset) / size.width;
    const fitHeight = Math.max(24, usable(viewport.clientHeight, style.paddingTop, style.paddingBottom) - inset) / size.height;
    const first = mode==='text' ? paperStack?.querySelector<HTMLElement>('.office-page') : null;
    const padding = first && getComputedStyle(first);
    const contentWidth = Math.max(1, size.width - (padding ? (parseFloat(padding.paddingLeft)||0)+(parseFloat(padding.paddingRight)||0) : 0));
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
    fit?.setAttribute('aria-pressed', String(mode === 'page'));
    if (slider) {
      slider.value = String(Math.round(scale * 100));
      slider.setAttribute('aria-valuetext', displayed);
    }
    width.setAttribute('aria-pressed', String(mode === 'width'));
    page.setAttribute('aria-pressed', String(mode === 'page'));
    actual.setAttribute('aria-pressed', String(mode === 100));
    smaller.disabled = scale <= .1;
    larger.disabled = scale >= maxPercent/100;
    syncStatus?.(Math.round(scale*100));
  }
  let readerFitFrame = 0;
  function change(next: Zoom, anchor?: ZoomPoint | boolean): void {
    const point = typeof anchor === "object" ? anchor : undefined;
    if (paperStack && !anchor) {
      paperX = paperY = 0;
      paperStack.style.removeProperty('translate');
    }
    if (typeof next !== 'number' || Number.isFinite(next) && next > 0) {
      mode = typeof next === 'number' ? Math.max(10, Math.min(maxPercent, next)) : next;
      localStorage.setItem(storage, String(mode));
    }
    if (readerFitFrame) {
      cancelAnimationFrame(readerFitFrame);
      readerFitFrame = 0;
    }
    if (!paper && !ribbon && (next === 'width' || next === 'page')) {
      // The PPTX reader can fit in a narrow Dock, then return to its previous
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
  if (paperView) {
    const zoom: PageZoom = {
      read:()=>({ mode, percent:Math.round(scale*100) }),
      preview:next=>Math.round(scaleFor(next)*100),
      apply:(next,layout)=>{
        if (layout) setPaperMode?.(layout);
        change(next);
        if (layout) viewport.scrollTop=0;
      },
    };
    syncStatus=paperView.mountZoomStatus(app,tools,toolbar,field,slider,smaller,larger,zoom,signal);
  }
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
  const observer = new ResizeObserver(() => resize());
  observer.observe(viewport);
  signal.addEventListener('abort', () => {
    observer.disconnect();
    if (readerFitFrame) cancelAnimationFrame(readerFitFrame);
  }, { once: true });
  resize();
  return () => resize();
}

export function mountDocumentPages(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement,
  pages: readonly HTMLElement[], options: PageListOptions) {
  const stack = element('div', 'document-pages');
  const count = pages.length;
  const viewportKey = options.rememberSlideViewport ? options.modeKey + ':viewport' : undefined;
  let storedViewport = storedSlideViewport(viewportKey);
  const restoredIndex = storedViewport ? pages.findIndex(page => page.dataset.slideId === storedViewport?.slideId) : -1;
  const transferredViewport = options.initialSlideViewport;
  let current = pageNumber(transferredViewport === undefined && restoredIndex >= 0 ? restoredIndex + 1 : options.initial, count);
  let restoreViewport = restoredIndex === current - 1 ? storedViewport
    : transferredViewport?.slideId === pages[current - 1]?.dataset.slideId ? transferredViewport ?? undefined : undefined;
  let positionedSlides = false;
  let previousSlideCenter: ZoomPoint | undefined;
  let mode: PageMode | 'spread' = options.papers && localStorage.getItem(options.modeKey) === 'spread'
    ? 'spread' : pageMode(options.modeKey, options.defaultMode);
  const coverKey = options.modeKey + ':cover';
  let cover = localStorage.getItem(coverKey) === 'true';
  const whitespaceKey = options.modeKey + ':compact-whitespace';
  let trimPaper = Boolean(options.papers && localStorage.getItem(whitespaceKey) === 'true');
  let spreadRows: { node: HTMLElement; start: number; end: number; width: number; spacer?: HTMLElement; spacerWidth?: number }[] = [];
  let resizeZoom: (() => void) | undefined;
  let resizeSlides: (() => void) | undefined;
  const title = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const detail = options.papers ? element('span', 'word-page-label') : undefined;
  let pendingScroll = 0;
  let scrollTarget: number | undefined;
  let resizeFrame = 0;
  let resizeTop: number | undefined;
  function restoreResizePosition(): void {
    const slide = pages[current - 1];
    if (!slide || !resizeTop || viewport.scrollTop !== 0
      || slide.getBoundingClientRect().top < viewport.getBoundingClientRect().bottom) return;
    viewport.scrollTop = resizeTop;
    scrollTarget = viewport.scrollTop;
  }
  const endResize = () => {
    cancelAnimationFrame(resizeFrame);
    resizeFrame = 0;
    resizeTop = undefined;
  };
  if (viewportKey) {
    let pendingWheel: { page: number; top: number; left: number; x: number; y: number } | undefined;
    const clearWheel = () => { pendingWheel = undefined; endResize() };
    for (const event of ['pointerdown', 'keydown', 'touchstart']) {
      viewport.addEventListener(event, clearWheel, { signal: options.signal, passive: true, capture: true });
    }
    viewport.addEventListener('wheel', event => {
      endResize();
      if (event.defaultPrevented || event.cancelable || event.ctrlKey || event.metaKey || event.shiftKey) return;
      for (let node = event.target instanceof HTMLElement ? event.target : null; node && node !== viewport; node = node.parentElement) {
        if (node.matches('input,textarea,select,video,[contenteditable=true]')) return;
        if (node.scrollHeight > node.clientHeight && /^(auto|scroll)$/.test(getComputedStyle(node).overflowY)) return;
      }
      const unit = event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? viewport.clientHeight : 1;
      // After the dock moves, Chromium may forward wheel input without
      // scrolling the new surface. Let compositor scrolling win if it occurs.
      if (!pendingWheel) {
        const pending = { page: current, top: viewport.scrollTop, left: viewport.scrollLeft, x: 0, y: 0 };
        pendingWheel = pending;
        requestAnimationFrame(() => requestAnimationFrame(() => {
          if (pendingWheel !== pending) return;
          pendingWheel = undefined;
          if (pending.page === current && pending.top === viewport.scrollTop && pending.left === viewport.scrollLeft) {
            viewport.scrollBy({ left: pending.x, top: pending.y, behavior: 'instant' });
          }
        }));
      }
      pendingWheel.x += event.deltaX * unit;
      pendingWheel.y += event.deltaY * unit;
    }, { signal: options.signal, passive: true });
    options.signal.addEventListener('abort', clearWheel, { once: true });
  }
  for (const [index, page] of pages.entries()) page.dataset.documentPage = String(index + 1);
  const workspaces = new Map<HTMLElement, HTMLElement>();
  const slideViews = options.slideWorkspace ? pages.map(page => {
    const workspace = element('div', 'office-slide-workspace');
    workspace.style.padding = slideWorkspaceInset + 'px';
    page.style.inlineSize = options.slideSize!.width + 'px';
    workspace.append(page);
    workspaces.set(page, workspace);
    return workspace;
  }) : pages;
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
    const refreshWorkspace = () => {
      if (workspaces.has(page)) {
        const reference = pages[current - 1];
        const before = reference?.getBoundingClientRect();
        sizeWorkspace(page);
        if (positionedSlides && before && reference) {
          const after = reference.getBoundingClientRect();
          viewport.scrollLeft += after.left - before.left;
          viewport.scrollTop += after.top - before.top;
          scrollTarget = viewport.scrollTop;
          rememberViewport();
        }
      }
    };
    const settled = () => {
      if (renders.get(page) !== render) return;
      refreshWorkspace();
      render.running = false;
      if (!options.slideSize) renders.delete(page);
      observer?.unobserve(page);
    };
    const result = options.populate(index, signal);
    refreshWorkspace();
    void Promise.resolve(result).then(settled, settled);
  }
  function sizeWorkspace(page: HTMLElement): void {
    const workspace = workspaces.get(page);
    if (!workspace || !workspace.isConnected) return;
    const paper = page.getBoundingClientRect();
    const outside = { top: 0, right: 0, bottom: 0, left: 0 };
    for (const shape of page.querySelectorAll<HTMLElement>('[data-slide-shape]')) {
      const rect = shape.getBoundingClientRect();
      if (!rect.width && !rect.height) continue;
      const overflow = { top: paper.top - rect.top, right: rect.right - paper.right,
        bottom: rect.bottom - paper.bottom, left: paper.left - rect.left };
      if (!shape.parentElement?.closest('[data-slide-shape]')) {
        shape.toggleAttribute('data-slide-outside-page', Object.values(overflow).some(distance => distance > .5));
      }
      outside.top = Math.max(outside.top, overflow.top);
      outside.right = Math.max(outside.right, overflow.right);
      outside.bottom = Math.max(outside.bottom, overflow.bottom);
      outside.left = Math.max(outside.left, overflow.left);
    }
    workspace.style.padding = [outside.top, outside.right, outside.bottom, outside.left]
      .map(value => Math.ceil(value + slideWorkspaceInset) + 'px').join(' ');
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
      const workspace = workspaces.get(page);
      if (workspace) workspace.style.padding = slideWorkspaceInset + 'px';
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
    stack.dataset.slidePageMode = mode;
    const active = pages[current - 1];
    const view = slideViews[current - 1];
    if (mode === 'single') {
      for (const mounted of Array.from(stack.children)) {
        if (mounted === view || !(mounted instanceof HTMLElement)) continue;
        if (mounted.contains(viewport.ownerDocument.activeElement)) viewport.focus({ preventScroll: true });
        const page = options.slideWorkspace ? mounted.firstElementChild as HTMLElement : mounted;
        observer?.unobserve(page);
        cancel(page, true);
        mounted.remove();
      }
      if (view && view.parentElement !== stack) stack.append(view);
      if (active && pending.has(active)) observer?.observe(active);
      return;
    }
    if (stack.childElementCount !== count) {
      if (view?.parentElement === stack) {
        stack.prepend(...slideViews.slice(0, current - 1));
        stack.append(...slideViews.slice(current));
      } else stack.replaceChildren(...slideViews);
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
    // When every slide fits after resizing, the browser clamps the old scroll
    // offset to zero. That scroll event is not a navigation to the first slide.
    if (options.slideSize && viewport.scrollHeight <= viewport.clientHeight + 1) return current;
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
  function viewportCenter(): ZoomPoint {
    return {
      x: viewport.clientLeft + viewport.clientWidth / 2,
      y: viewportKey && mode === 'continuous' ? continuousPageInset
        : viewport.clientTop + viewport.clientHeight / 2,
    };
  }
  function viewportPoint(offset = viewportCenter()): ZoomPoint {
    const frame = viewport.getBoundingClientRect();
    return { x: frame.left + offset.x, y: frame.top + offset.y };
  }
  function measureViewport(center?: ZoomPoint): SlideViewport | undefined {
    if (!viewportKey || !positionedSlides || !viewport.clientWidth || !viewport.clientHeight) return;
    const page = pages[current - 1];
    const slideId = page?.dataset.slideId;
    const bounds = page?.getBoundingClientRect();
    if (!slideId || !bounds?.width || !bounds.height) return;
    const point = viewportPoint(center);
    return { slideId, x: (point.x - bounds.left) / bounds.width, y: (point.y - bounds.top) / bounds.height };
  }
  function rememberViewport(): void {
    const anchor = measureViewport();
    if (!anchor || !viewportKey) return;
    if (anchor.slideId === storedViewport?.slideId && anchor.x === storedViewport.x && anchor.y === storedViewport.y) return;
    storedViewport = anchor;
    localStorage.setItem(viewportKey, JSON.stringify(anchor));
  }
  function preserveViewport(): (() => void) | undefined {
    if (!options.slideWorkspace) return;
    const anchor = measureViewport(previousSlideCenter) ?? storedViewport;
    if (!anchor) return;
    return () => {
      if (options.signal.aborted || anchor.slideId !== pages[current - 1]?.dataset.slideId) return;
      restoreViewport = anchor;
      resizeSlides?.();
    };
  }
  function resizeSlide(scale: number, point?: ZoomPoint): void {
    const underPointer = point && viewport.ownerDocument.elementFromPoint(point.x, point.y)?.closest<HTMLElement>('.slide-surface[data-document-page]');
    const slide = underPointer && stack.contains(underPointer) ? underPointer : pages[current - 1];
    const beforePoint = point ?? viewportPoint(previousSlideCenter);
    const before = slide?.getBoundingClientRect();
    const fraction = (offset: number, size: number) => {
      const ratio = offset / Math.max(size, 1);
      // At the end of continuous view, the reference point can sit before the last slide.
      return viewportKey && positionedSlides ? ratio : Math.min(1, Math.max(0, ratio));
    };
    for (const page of pages) page.style.inlineSize = options.slideSize!.width * scale + 'px';
    if (workspaces.size) for (const page of renders.keys()) sizeWorkspace(page);
    if (slide && before) {
      const after = slide.getBoundingClientRect();
      const afterPoint = point ?? viewportPoint();
      const saved = restoreViewport?.slideId === slide.dataset.slideId ? restoreViewport : undefined;
      const x = saved?.x ?? fraction(beforePoint.x - before.left, before.width);
      const y = saved?.y ?? fraction(beforePoint.y - before.top, before.height);
      viewport.scrollLeft += after.left + x * after.width - afterPoint.x;
      if (saved || positionedSlides) viewport.scrollTop += after.top + y * after.height - afterPoint.y;
      else viewport.scrollTop = mode === 'continuous' ? position(slide) - 8
        : workspaces.has(slide) ? position(slide) - slideWorkspaceInset : 0;
      if (positionedSlides && !point && mode === 'continuous' && viewport.clientHeight) {
        // Dock reparenting can reset scrollTop before ResizeObserver delivers
        // the new size. Do not turn the transient offset into a page change.
        const view = viewport.getBoundingClientRect();
        const active = slide.getBoundingClientRect();
        if (active.top >= view.bottom || active.bottom <= view.top) viewport.scrollTop = position(slide) - 8;
      }
    }
    endResize();
    if (viewportKey && mode === 'continuous' && positionedSlides && !point && current > 1 && viewport.scrollTop > 0) {
      // Reparenting the editor can reset the scroll offset a frame after the
      // last resize callback. A user gesture or explicit page jump takes priority.
      resizeTop = viewport.scrollTop;
      resizeFrame = requestAnimationFrame(() => {
        resizeFrame = requestAnimationFrame(() => {
          restoreResizePosition();
          endResize();
        });
      });
    }
    positionedSlides = true;
    if (workspaces.size) previousSlideCenter = viewportCenter();
    restoreViewport = undefined;
    scrollTarget = viewport.scrollTop;
    update();
    rememberViewport();
  }
  function choosePage(page: number): void {
    if (page !== current) options.beforeSelect?.(current);
    current = page;
  }
  function jump(page: number, offset = 0): void {
    endResize();
    choosePage(pageNumber(page, count));
    if (options.slideSize && mode === 'single') arrangeSlides();
    else if (mode === 'spread') for (const row of spreadRows) {
      const shown = current >= row.start && current <= row.end;
      row.node.hidden = !shown;
      for (const page of pages.slice(row.start - 1, row.end)) page.hidden = !shown;
    } else {
      for (const [index, page] of pages.entries()) page.hidden = mode === 'single' && index + 1 !== current;
    }
    const target = pages[current - 1];
    if (target) {
      viewport.scrollTop = offset || mode === 'continuous'
        ? position(target) - 8 + target.getBoundingClientRect().height * offset
        : workspaces.has(target) ? position(target) - slideWorkspaceInset : 0;
    }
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
    previousSlideCenter = undefined;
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
    resizeSlides = mountPageZoom(app, viewport, toolbar, zoomKey + ':slide-zoom',
      () => ({ ...options.slideSize!, inset: options.slideWorkspace ? slideWorkspaceInset : 0 }), resizeSlide, options.signal, undefined, undefined, options.slideZoomTools);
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
    }), options.signal, { stack, mountZoomStatus: options.mountZoomStatus }, next=>{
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
        restoreResizePosition();
        const atTarget = scrollTarget !== undefined && Math.abs(viewport.scrollTop - scrollTarget) < 1;
        scrollTarget = undefined;
        if (!atTarget) {
          choosePage(pageAtViewport());
          update();
        }
      }
      rememberViewport();
    });
  }, { signal: options.signal, passive: true });
  options.signal.addEventListener('abort', () => cancelAnimationFrame(pendingScroll), { once: true });
  bindPageKeys(viewport, () => current, count, jump, options.signal, turn, !!options.slideSize);
  return { jump, relayout, rememberViewport, preserveViewport, measureViewport };
}
