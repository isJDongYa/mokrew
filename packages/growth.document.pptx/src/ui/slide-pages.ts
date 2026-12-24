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
import { optionalField } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { element } from '@mokrew/workbench/ui/elements';
import { connectSlideZoom } from './slide-zoom.js';
import { type PageMode, type PageStackOptions, bindPageKeys, createPageControls, mountPageZoom, pageMode, pageNumber, trackPageScroll, continuousPageInset, type ZoomPoint } from '@mokrew/document/ui/document-pages';

const slideWorkspaceInset = 36;
export type SlideViewport = { slideId: string; x: number; y: number };

function storedSlideViewport(key: string | undefined): SlideViewport | undefined {
  if (!key) return;
  try {
    const anchor: unknown = JSON.parse(localStorage.getItem(key) ?? 'null');
    if (!anchor || typeof anchor !== 'object' || !('slideId' in anchor) || !('x' in anchor) || !('y' in anchor)) return;
    const { slideId, x, y } = anchor;
    if (typeof slideId === 'string' && typeof x === 'number' && Number.isFinite(x)
      && typeof y === 'number' && Number.isFinite(y)) return { slideId, x, y };
  } catch { /* Use the initial page for a damaged view preference. */ }
  return undefined;
}

type SlidePages = PageStackOptions & {
  slideSize: { width: number; height: number };
  populate: (index: number, signal: AbortSignal) => void | Promise<void>;
  beforeSelect?: (previous: number) => void;
  defaultMode: PageMode;
  cancelObsoletePages: boolean;
  rememberSlideViewport?: boolean;
  initialSlideViewport?: SlideViewport | null;
  slideWorkspace?: boolean;
  slideZoomTools?: HTMLElement;
};

export function mountSlidePages(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement,
  pages: readonly HTMLElement[], options: SlidePages) {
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
  let mode = pageMode(options.modeKey, options.defaultMode);
  const scroll = trackPageScroll(viewport, pages, options.signal, {
    continuous: () => mode === 'continuous',
    beforeMeasure: restoreResizePosition,
    ...optionalField('afterScroll', viewportKey ? rememberViewport : undefined),
    select(index) {
      // Resizing may make every slide fit, clamping scrollTop to zero.
      if (viewport.scrollHeight > viewport.clientHeight + 1) choosePage(index);
      update();
    },
  });
  const { position } = scroll;
  let resizeSlides: (() => void) | undefined;
  let resizeFrame = 0;
  let resizeTop: number | undefined;
  function restoreResizePosition(): void {
    const slide = pages[current - 1];
    if (!slide || !resizeTop || viewport.scrollTop !== 0
      || slide.getBoundingClientRect().top < viewport.getBoundingClientRect().bottom) return;
    viewport.scrollTop = resizeTop;
    scroll.mark();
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
  const workspaces = new Map<HTMLElement, HTMLElement>();
  const slideViews = options.slideWorkspace ? pages.map(page => {
    const workspace = element('div', 'office-slide-workspace');
    workspace.style.padding = slideWorkspaceInset + 'px';
    page.style.inlineSize = options.slideSize.width + 'px';
    workspace.append(page);
    workspaces.set(page, workspace);
    return workspace;
  }) : pages;
  stack.dataset.slidePages = '';

  const pending = new Set(pages);
  const renders = new Map<HTMLElement, { controller: AbortController; running: boolean }>();
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) if (entry.target instanceof HTMLElement) {
      const index = Number(entry.target.dataset.documentPage);
      if (!stack.contains(entry.target) || (mode === 'single' && index !== current)) continue;
      if (entry.isIntersecting && !entry.target.hidden) populate(index);
      else if (options.cancelObsoletePages && index !== current) cancel(entry.target);
    }
  }, { root: viewport, rootMargin: '160px 0px' });
  arrangeSlides();
  viewport.append(stack);
  options.signal.addEventListener('abort', () => observer.disconnect(), { once: true });
  function populate(index: number): void {
    const page = pages[index - 1];
    if (!page || !stack.contains(page) || options.signal.aborted || !pending.delete(page)) return;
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
          scroll.mark();
          rememberViewport();
        }
      }
    };
    const settled = () => {
      if (renders.get(page) !== render) return;
      refreshWorkspace();
      render.running = false;
      observer.unobserve(page);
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
    page.style.removeProperty('background');
    delete page.dataset.slideBackground;
    delete page.dataset.documentRevision;
    const workspace = workspaces.get(page);
    if (workspace) workspace.style.padding = slideWorkspaceInset + 'px';
    pending.add(page);
  }
  function update(): void {
    controls.update(current, mode);
    options.select(current);
    if (options.cancelObsoletePages) for (const [page, render] of renders) {
      const distance = Math.abs(Number(page.dataset.documentPage) - current);
      if (render.running && distance > (mode === 'single' ? 0 : 2)) cancel(page);
    }
    populate(current);
  }
  function observeMountedPages(): void {
    for (const page of pending) if (stack.contains(page)) observer.observe(page);
  }
  function arrangeSlides(): void {
    stack.dataset.slidePageMode = mode;
    const active = pages[current - 1];
    const view = slideViews[current - 1];
    if (mode === 'single') {
      for (const mounted of Array.from(stack.children)) {
        if (mounted === view || !(mounted instanceof HTMLElement)) continue;
        if (mounted.contains(viewport.ownerDocument.activeElement)) viewport.focus({ preventScroll: true });
        const page = options.slideWorkspace ? mounted.firstElementChild : mounted;
        if (page instanceof HTMLElement) {
          observer.unobserve(page);
          cancel(page, true);
        }
        mounted.remove();
      }
      if (view && view.parentElement !== stack) stack.append(view);
      if (active && pending.has(active)) observer.observe(active);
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
    if (!viewportKey) return;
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
    for (const page of pages) page.style.inlineSize = options.slideSize.width * scale + 'px';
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
    if (viewportKey || workspaces.size) previousSlideCenter = viewportCenter();
    restoreViewport = undefined;
    scroll.mark();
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
    if (mode === 'single') arrangeSlides();
    else for (const page of pages) page.hidden = false;
    scroll.jump(current, offset, options.slideWorkspace ? slideWorkspaceInset : undefined);
    update();
    rememberViewport();
  }
  function setMode(next: PageMode): void {
    if (mode === next) return;
    const index = current;
    scroll.keepSelection(index, offset => {
      mode = next;
      previousSlideCenter = undefined;
      localStorage.setItem(options.modeKey, mode);
      arrangeSlides();
      jump(index, offset);
    });
  }
  const controls = createPageControls(app, count, jump, setMode);
  toolbar.append(controls.bar);
  jump(current);
  const zoomKey = options.modeKey.replace(/:edit-mode$/u, ':mode');
  resizeSlides = mountPageZoom(app, viewport, toolbar, zoomKey + ':slide-zoom',
    () => ({ ...options.slideSize, inset: options.slideWorkspace ? slideWorkspaceInset : 0 }), resizeSlide, options.signal, {
      controlsClass: 'slide-zoom-controls', sliderClass: 'slide-zoom-slider',
      label: officeLabel(app, ['幻灯片缩放滑杆', 'Slide zoom slider']),
      initial: 'width', maxPercent: 400, watchFit: !options.slideZoomTools,
      connect: controls => connectSlideZoom(app, viewport, options.signal, options.slideZoomTools, controls),
    });
  bindPageKeys(viewport, () => current, count, jump, options.signal, undefined, true);
  return { jump, rememberViewport, preserveViewport, measureViewport };
}
