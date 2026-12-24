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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { type PageMode, type PageStackOptions, bindPageKeys, createPageControls, mountPageZoom, pageMode, pageNumber, trackPageScroll } from '@mokrew/document/ui/document-pages';
import { connectWordZoom } from './word-zoom.js';

type WordPages = PageStackOptions & {
  paperZoomToolbar?: HTMLElement;
  papers: readonly { width: number; height: number; label?: string }[];
};

export function mountWordPages(app: Workbench, viewport: HTMLElement, toolbar: HTMLElement,
  pages: readonly HTMLElement[], options: WordPages) {
  const stack = element('div', 'document-pages');
  const count = pages.length;
  let current = pageNumber(options.initial, count);
  let mode: PageMode | 'spread' = localStorage.getItem(options.modeKey) === 'spread'
    ? 'spread' : pageMode(options.modeKey);
  const coverKey = options.modeKey + ':cover';
  let cover = localStorage.getItem(coverKey) === 'true';
  const whitespaceKey = options.modeKey + ':compact-whitespace';
  let trimPaper = localStorage.getItem(whitespaceKey) === 'true';
  let spreadRows: { node: HTMLElement; start: number; end: number; width: number; spacer?: HTMLElement; spacerWidth?: number }[] = [];
  let resizeZoom: (() => void) | undefined;
  const title = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const detail = element('span', 'word-page-label');
  stack.dataset.wordPages = '';
  const scroll = trackPageScroll(viewport, pages, options.signal, {
    continuous: () => mode === 'continuous',
    bounds: visiblePage,
    select(index) { current = index; update() },
  });
  const { position, atEnd, pageAtViewport } = scroll;
  arrange();
  viewport.append(stack);
  function update(): void {
    controls.update(current, mode === 'spread' ? undefined : mode);
    spreadButton.setAttribute('aria-pressed', String(mode === 'spread'));
    coverButton.hidden = mode !== 'spread';
    coverButton.setAttribute('aria-pressed', String(cover));
    whitespace.hidden = mode !== 'continuous';
    whitespace.setAttribute('aria-pressed', String(trimPaper));
    const label = options.papers[current - 1]?.label ?? '';
    detail.textContent = label;
    const pageField=controls.bar.querySelector<HTMLInputElement>('input[type=number]');
    if (pageField) {
      const physical=title('实际页序','Physical page')+' '+current+' / '+count;
      pageField.title=label && label!==String(current) ? physical+' · '+title('文档页码','Document page label')+' '+label : physical;
      pageField.setAttribute('aria-description',pageField.title);
    }
    detail.hidden = !label || label === String(current);
    detail.setAttribute('aria-label', title('文档编号 ', 'Document page label ') + label);
    options.select(current);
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
  function arrange(): void {
    spreadRows = [];
    stack.toggleAttribute('data-word-trim-whitespace', trimPaper && mode === 'continuous');
    if (mode !== 'spread') {
      stack.replaceChildren(...pages);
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
      spreadRows.push({ node, start: index + 1, end, width, ...optionalField('spacer', spacer), spacerWidth });
      fragment.append(node);
      index = end;
    }
    stack.replaceChildren(fragment);
  }
  function turn(page: number, step: number): number {
    if (mode !== 'spread') return page + step;
    const index = spreadRows.findIndex(row => page >= row.start && page <= row.end);
    return spreadRows[index + step]?.start ?? (step < 0 ? 0 : count + 1);
  }
  function location() {
    const end = mode === 'continuous' && atEnd();
    const atJump = scroll.atTarget();
    const index = mode !== 'continuous' || atJump ? current : pageAtViewport();
    const page = pages[index - 1];
    const base = page ? position(page) - 8 : 0;
    const offset = (viewport.scrollTop - base) / Math.max(1, page ? visiblePage(page).height : 1);
    return { index, offset, end };
  }
  function restoreLocation({ index, offset, end }: ReturnType<typeof location>) {
    const page = pages[index - 1];
    if (end) {
      current = count;
      viewport.scrollTop = viewport.scrollHeight;
    } else if (page) {
      current = index;
      viewport.scrollTop = position(page) - 8 + visiblePage(page).height * offset;
    }
    scroll.mark();
    update();
  }
  function relayout(change: () => void): void {
    const anchor = location();
    change();
    restoreLocation(anchor);
  }
  function jump(page: number, offset = 0): void {
    current = pageNumber(page, count);
    if (mode === 'spread') for (const row of spreadRows) {
      const shown = current >= row.start && current <= row.end;
      row.node.hidden = !shown;
      for (const page of pages.slice(row.start - 1, row.end)) page.hidden = !shown;
    } else {
      for (const [index, page] of pages.entries()) page.hidden = mode === 'single' && index + 1 !== current;
    }
    scroll.jump(current, offset);
    update();
  }
  function setMode(next: PageMode | 'spread', nextCover = cover): void {
    if (mode === next && cover === nextCover) return;
    const index = current;
    scroll.keepSelection(index, offset => {
      mode = next;
      cover = nextCover;
      localStorage.setItem(options.modeKey, mode);
      localStorage.setItem(coverKey, String(cover));
      arrange();
      jump(index, offset);
      resizeZoom?.();
      jump(index, offset);
    });
  }
  const controls = createPageControls(app, count, jump, setMode, undefined, turn);
  const whitespace = button(title('折叠页间白边', 'Hide page whitespace'), toggleWhitespace, 'rows-3');
  function toggleWhitespace(): void {
    if (mode !== 'continuous' || viewport.hasAttribute('data-word-story-editing')) return;
    relayout(() => {
      trimPaper = !trimPaper;
      stack.toggleAttribute('data-word-trim-whitespace', trimPaper);
      localStorage.setItem(whitespaceKey, String(trimPaper));
    });
  }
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
  const spreadButton = button(title('对页', 'Facing pages'), () => setMode('spread'), 'book-open');
  const coverButton = button(title('独立封面', 'Separate cover'), () => setMode('spread', !cover), 'book');
  controls.modes.append(spreadButton, coverButton);
  controls.bar.append(detail);
  toolbar.append(controls.bar);
  jump(current);
  const zoomKey = options.modeKey;
  const papers = options.papers;
  const widest = papers.reduce((maximum, paper) => Math.max(maximum, paper.width), 1);
  const tallest = papers.reduce((maximum, paper) => Math.max(maximum, paper.height), 1);
  const zoomTools = options.paperZoomToolbar ?? toolbar;
  resizeZoom = mountPageZoom(app, viewport, zoomTools, zoomKey + ':paper-zoom', () => ({
    width: mode === 'spread' ? spreadRows.reduce((maximum, row) => Math.max(maximum, row.width), 1) : widest,
    height: tallest, gap: mode === 'spread' ? 12 : 0,
  }), scale => relayout(() => {
    // CSS zoom rounds each inline and table row during layout. Reserve
    // the scaled sheet footprint but scale only its painted output.
    for (const [index, page] of pages.entries()) {
      const paper = itemAt(papers, index);
      const paintedScale = scale * (Number(page.style.getPropertyValue('--word-device-scale')) || 1);
      page.style.setProperty('--word-page-zoom', String(scale));
      if (page.hasAttribute('data-document-page')) page.toggleAttribute('data-word-enlarged', scale > 1);
      page.style.setProperty('--word-scale-inline', (paintedScale - 1) * paper.width / 2 + 'px');
      page.style.setProperty('--word-scale-block', (paintedScale - 1) * paper.height + 'px');
    }
    for (const row of spreadRows) if (row.spacer && row.spacerWidth !== undefined) row.spacer.style.inlineSize = row.spacerWidth * scale + 'px';
  }), options.signal, {
    controlsClass: 'word-zoom-controls', sliderClass: 'word-zoom-slider',
    label: title('文档缩放滑杆', 'Document zoom slider'), initial: 'natural', maxPercent: 500,
    textPadding() {
      const first = stack.querySelector<HTMLElement>('.office-page');
      if (!first) return 0;
      const padding = getComputedStyle(first);
      return (parseFloat(padding.paddingLeft) || 0) + (parseFloat(padding.paddingRight) || 0);
    },
    connect: controls => connectWordZoom(app, viewport, stack, zoomTools, options.signal, next => {
      // A caret can be on a later sheet than the one at the top of the viewport.
      const selection=viewport.ownerDocument.getSelection();
      const anchor=selection?.focusNode;
      const owner=anchor instanceof Element?anchor:anchor?.parentElement;
      const page=owner?.closest<HTMLElement>('.office-page[data-document-page]');
      if (page && stack.contains(page)) current=Number(page.dataset.documentPage);
      setMode(next);
      jump(current);
    }, controls),
  });
  bindPageKeys(viewport, () => current, count, jump, options.signal, turn);
  return { jump, relayout, location, restoreLocation };
}
