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
import type { SlideCommand } from './slide-command.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { button, element, icon, textButton } from '@mokrew/workbench/ui/elements';
import { mountSlidePages } from './slide-pages.js';
import { planSlideThumbnailDrop, selectSlidePages, slideRosterSignature, slideSectionGroups } from './slide-navigation.js';
import type { SlideNavigationEdit, SlidePageSelection } from './slide-navigation.js';
import { mountSlideThumbnailDrag } from './slide-thumbnail-drag.js';
import type { SlideInsertionPoint } from './slide-thumbnail-drag.js';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Page = { id: string; label: string; hidden: boolean };
type SlideView = { name: string; pages: Page[]; sections: Fields[]; width: number; height: number };
export type SlideWindowArrangement = 'horizontal' | 'vertical' | 'cascade';
type SlideViewPanel = { dialog: HTMLDialogElement; refresh: () => void };

function presentationWindow(app: Workbench, className: string, title: Caption, parent: AbortSignal) {
  const local = (caption: Caption) => officeLabel(app, caption);
  const caption = local(title);
  const dialog = element('dialog', className);
  dialog.setAttribute('aria-label', caption);
  const header = element('header', 'panel-toolbar');
  const name = element('strong', '', caption);
  header.append(name, button(local(['关闭', 'Close']), () => dialog.close(), 'x'));
  dialog.append(header);
  const lifetime = new AbortController();
  const close = () => { lifetime.abort(); dialog.remove() };
  parent.addEventListener('abort', close, { once: true });
  dialog.addEventListener('close', () => { parent.removeEventListener('abort', close); close() }, { once: true });
  return { dialog, header, name, local, signal: lifetime.signal };
}

export function openSlideCompanion(app: Workbench, options: {
  source: () => SlideView;
  active: number;
  workspace: HTMLElement;
  key: string;
  canvas: (index: number) => HTMLElement;
  render: (index: number, navigate: (index: number) => void, canvas: HTMLElement, signal: AbortSignal) => void | Promise<void>;
  parent: AbortSignal;
}): SlideViewPanel & { arrange: (mode: SlideWindowArrangement) => void } {
  const { dialog, header, name, signal } = presentationWindow(app, 'office-slide-companion', ['演示文稿第二视图', 'Second presentation view'], options.parent);
  const toolbar = element('div', 'office-page-tools office-slide-companion-tools');
  const viewport = element('div', 'document-body office-slide-companion-body');
  viewport.setAttribute('aria-label', officeLabel(app, ['独立幻灯片查看区', 'Independent slide viewport']));
  dialog.append(toolbar, viewport);
  let partId = options.source().pages[options.active - 1]?.id;
  let request: AbortController | undefined;

  function refresh(): void {
    if (signal.aborted) return;
    request?.abort();
    request = new AbortController();
    const active = AbortSignal.any([signal, request.signal]);
    const { name: sourceName, pages, width, height } = options.source();
    name.setAttribute('title', sourceName);
    name.textContent = sourceName;
    viewport.replaceChildren();
    toolbar.replaceChildren();
    const start = Math.max(1, pages.findIndex(page => page.id === partId) + 1);
    let navigate = (_page: number) => {};
    const surfaces = pages.map((_page, index) => options.canvas(index));
    navigate = mountSlidePages(app, viewport, toolbar, surfaces, {
      initial: start, signal: active, modeKey: options.key + ':companion:mode', defaultMode: 'single',
      slideSize: { width: width / 9525, height: height / 9525 },
      cancelObsoletePages: true,
      populate: (index, pageSignal) => options.render(index - 1, page => navigate(page), itemAt(surfaces, index - 1), pageSignal),
      select(index) {
        partId = pages[index - 1]?.id;
        dialog.dataset.slideCompanionPage = String(index);
      },
    }).jump;
  }

  const center = options.workspace.querySelector<HTMLElement>(':scope > .office-center') ?? options.workspace;
  const primary = element('button', 'office-slide-primary-title');
  primary.type = 'button';
  primary.textContent = options.source().name;
  const restore = () => {
    delete center.dataset.slideArrangement;
    delete center.dataset.slideFront;
    primary.remove();
  };
  signal.addEventListener('abort', restore, { once: true });
  const raise = (event: Event) => {
    if (center.dataset.slideArrangement !== 'cascade' || !(event.target instanceof Node)) return;
    center.dataset.slideFront = dialog.contains(event.target) ? 'second' : 'first';
  };
  center.addEventListener('pointerdown', raise, { capture: true, signal });
  center.addEventListener('focusin', raise, { signal });
  const dock = button(officeLabel(app, ['并排查看', 'View side by side']), () => {
    arrange(dialog.dataset.arrangement ? undefined : 'vertical');
  }, 'columns-2');
  function arrange(mode?: SlideWindowArrangement) {
    restore();
    const split = Boolean(mode);
    dialog.classList.toggle('office-slide-docked-view', split);
    if (mode) {
      dialog.dataset.arrangement = mode;
      center.dataset.slideArrangement = mode;
      if (mode === 'cascade') {
        center.dataset.slideFront = 'second';
        center.prepend(primary);
      }
    } else delete dialog.dataset.arrangement;
    const target = !mode ? document.body : mode === 'vertical' ? options.workspace : center;
    if (target !== dialog.parentElement) target.append(dialog);
    dialog.style.removeProperty('width');
    dialog.style.removeProperty('height');
    dock.focus({ preventScroll: true });
    const label = split ? officeLabel(app, ['恢复浮动窗口', 'Restore floating window']) : officeLabel(app, ['并排查看', 'View side by side']);
    dock.dataset.hint = label;
    dock.setAttribute('aria-label', label);
  }
  header.append(element('small', 'muted', officeLabel(app, ['只读', 'Read only'])), dock);
  document.body.append(dialog);
  dialog.show();
  refresh();
  return { dialog, refresh, arrange };
}

export function openSlideSorter(app: Workbench, options: {
  source: () => SlideView;
  active: number;
  render: (index: number) => HTMLElement;
  navigate: (index: number) => void;
  isCollapsed: (id: string) => boolean;
  setCollapsed: (id: string, hide: boolean) => void;
  apply: (commands: SlideCommand[], roster: string, intent?: SlideNavigationEdit) =>
    Promise<{ ids: string[]; active: string } | undefined>;
  parent: AbortSignal;
}): SlideViewPanel {
  const { dialog, signal, local } = presentationWindow(app, 'office-slide-sorter', ['幻灯片浏览', 'Slide sorter'], options.parent);
  const tools = element('div', 'panel-toolbar office-slide-sorter-tools');
  const status = element('span', 'muted');
  status.setAttribute('role', 'status');
  const grid = element('div', 'office-slide-sorter-grid');
  grid.setAttribute('role', 'listbox');
  grid.setAttribute('aria-label', local(['幻灯片网格', 'Slide grid']));
  grid.setAttribute('aria-multiselectable', 'true');
  const first = options.source().pages[options.active - 1]?.id;
  const selected = new Set<string>(first ? [first] : []);
  const selection: SlidePageSelection = { ids: selected, ...(first ? { pivot: first } : {}) };
  let observer: IntersectionObserver | undefined;
  let dragEvents: AbortController | undefined;
  let busy = false;
  const hide = textButton(local(['隐藏所选', 'Hide selected']), () => apply(true), 'eye-off');
  const show = textButton(local(['显示所选', 'Show selected']), () => apply(false), 'eye');
  const jump = textButton(local(['转到所选页', 'Go to selected slide']), () => {
    const index = options.source().pages.findIndex(page => selected.has(page.id));
    if (index < 0) return;
    dialog.close();
    options.navigate(index + 1);
  }, 'arrow-right-to-line');
  tools.append(status, hide, show, jump);
  dialog.append(tools, grid);
  signal.addEventListener('abort', () => {
    observer?.disconnect();
    dragEvents?.abort();
  }, { once: true });

  function visibleCards() {
    return [...grid.querySelectorAll<HTMLButtonElement>('.office-slide-sorter-cards:not([hidden]) > [data-sorter-slide]')];
  }

  function paintSelection() {
    const pages = options.source().pages.filter(page => selected.has(page.id));
    const shown = new Set(visibleCards().map(card => card.dataset.sorterSlide).filter(id => id !== undefined));
    const folded = pages.filter(page => !shown.has(page.id)).length;
    status.textContent = folded
      ? local(['已选择 ' + pages.length + ' 页，其中 ' + folded + ' 页已收起', pages.length + ' selected, ' + folded + ' in collapsed sections'])
      : local(['已选择 ' + pages.length + ' 页', pages.length + ' selected']);
    hide.disabled = busy || !pages.some(page => !page.hidden);
    show.disabled = busy || !pages.some(page => page.hidden);
    jump.disabled = busy || pages.length !== 1;
    for (const row of grid.querySelectorAll<HTMLElement>('[data-sorter-slide]')) {
      row.setAttribute('aria-selected', String(row.dataset.sorterSlide !== undefined && selected.has(row.dataset.sorterSlide)));
    }
  }

  function pick(id: string, event: Pick<MouseEvent, 'shiftKey' | 'metaKey' | 'ctrlKey'>) {
    selectSlidePages(selection, visibleCards().map(card => card.dataset.sorterSlide).filter(id => id !== undefined), id, event);
    paintSelection();
  }

  function toggleSection(id: string) {
    const open = options.isCollapsed(id);
    options.setCollapsed(id, !open);
    for (const section of grid.querySelectorAll<HTMLElement>('[data-sorter-section]')) {
      if (section.dataset.sorterSection !== id) continue;
      section.querySelector('button')?.setAttribute('aria-expanded', String(open));
      const cards = section.querySelector<HTMLElement>('.office-slide-sorter-cards');
      if (cards) cards.hidden = !open;
    }
    paintSelection();
  }

  function apply(hidden: boolean) {
    if (busy) return;
    const { pages, sections } = options.source();
    const commands = pages.filter(page => selected.has(page.id) && page.hidden !== hidden)
      .map(page => ({ kind: 'presentation.setSlideHidden', slideId: page.id, hidden }));
    if (commands.length) applyChanges(commands, slideRosterSignature(pages.map(page => page.id), sections));
  }

  function applyChanges(commands: SlideCommand[], roster: string, intent?: SlideNavigationEdit, destination?: string | null) {
    if (busy) return;
    busy = true;
    paintSelection();
    app.act(async () => {
      let focus: string | undefined;
      try {
        const result = await options.apply(commands, roster, intent);
        if (result) {
          if (destination) options.setCollapsed(destination, false);
          selected.clear();
          for (const id of result.ids) selected.add(id);
          selection.pivot = focus = result.active;
        }
      } finally {
        busy = false;
        if (!signal.aborted) refresh(focus);
      }
    });
  }

  function refresh(focus?: string) {
    if (signal.aborted) return;
    finishBox(true);
    const { pages, sections } = options.source();
    const focused = document.activeElement instanceof HTMLElement && grid.contains(document.activeElement) ? document.activeElement : undefined;
    const focusedSlide = focus ?? focused?.dataset.sorterSlide;
    const focusedSection = focused?.closest<HTMLElement>('[data-sorter-section]')?.dataset.sorterSection;
    const scroll = grid.scrollTop;
    observer?.disconnect();
    dragEvents?.abort();
    dragEvents = new AbortController();
    const slideIds = pages.map(page => page.id);
    const roster = slideRosterSignature(slideIds, sections);
    const dropPoints = new Map<HTMLElement, SlideInsertionPoint>();
    const registerDrag = mountSlideThumbnailDrag(app, grid, dragEvents.signal, {
      slideIds,
      pickUp: id => {
        const ids = busy ? [] : selected.has(id) ? slideIds.filter(candidate => selected.has(candidate)) : [id];
        const active = selection.pivot && ids.includes(selection.pivot) ? selection.pivot : id;
        return { ids, active };
      },
      targetAt(x, y) {
        const marker = document.elementFromPoint(x, y)?.closest<HTMLElement>('[data-sorter-slide], [data-sorter-section] > button');
        const point = marker && dropPoints.get(marker);
        if (!marker || !point) return;
        if (!marker.dataset.sorterSlide) return { ...point, marker, side: 'after' };
        const rect = marker.getBoundingClientRect();
        const after = getComputedStyle(grid).direction === 'rtl' ? x <= rect.left + rect.width / 2 : x >= rect.left + rect.width / 2;
        return { ...point, position: point.position + Number(after), marker, side: after ? 'after' : 'before' };
      },
      drop(target, ids, active, copy) {
        const { commands, intent } = planSlideThumbnailDrop(target, ids, active, copy);
        applyChanges(commands, roster, intent, target.sectionId);
      },
    });
    const painted = new IntersectionObserver(changes => {
      if (signal.aborted || observer !== painted) return;
      for (const { target, isIntersecting } of changes) {
        if (!isIntersecting || target.closest('.office-slide-sorter-cards[hidden]')) continue;
        painted.unobserve(target);
        const index = Number(target.getAttribute('data-sorter-index') ?? undefined);
        if (!target.childElementCount && Number.isInteger(index)) target.append(options.render(index));
      }
    }, { root: grid, rootMargin: '120px' });
    observer = painted;

    const slideCard = (index: number, sectionId: string | null, sectionName?: string) => {
      const page = itemAt(pages, index);
      const item = button(String(index + 1) + ' ' + page.label, event => pick(page.id, event), undefined, 'office-slide-sorter-card');
      item.textContent = '';
      item.setAttribute('role', 'option');
      item.dataset.sorterSlide = page.id;
      item.dataset.hiddenSlide = String(page.hidden);
      const frame = element('span', 'office-slide-sorter-card-preview');
      frame.dataset.sorterIndex = String(index);
      frame.setAttribute('aria-hidden', 'true');
      painted.observe(frame);
      const subtitle = element('span', '', String(index + 1) + ' · ' + page.label);
      if (page.hidden) subtitle.append(element('small', 'muted', local(['已隐藏', 'Hidden'])));
      item.append(frame, subtitle);
      dropPoints.set(item, { position: index, sectionId, ...optionalField('sectionName', sectionName) });
      registerDrag(item, page.id, page.label, frame);
      item.addEventListener('dblclick', () => {
        dialog.close();
        options.navigate(index + 1);
      });
      return item;
    };

    let position = 0;
    const groups = slideSectionGroups(slideIds, sections).map(({ section, indexes }) => {
      const start = indexes[0] ?? position;
      position = start + indexes.length;
      const cards = element('div', 'office-slide-sorter-cards');
      cards.append(...indexes.map(index => slideCard(index, section?.id ?? null, section?.name)));
      if (!section) return cards;
      const group = element('div', 'office-slide-sorter-section');
      const name = section.name || local(['未命名节', 'Untitled section']);
      const title = button(name, () => toggleSection(section.id), undefined, 'office-slide-section-title');
      const id = 'slide-sorter-' + crypto.randomUUID();
      group.dataset.sorterSection = section.id;
      group.setAttribute('role', 'group');
      group.setAttribute('aria-labelledby', id);
      title.id = id;
      cards.id = id + '-cards';
      title.setAttribute('aria-controls', cards.id);
      title.prepend(icon(indexes.length ? 'chevron-right' : 'folder'));
      cards.hidden = options.isCollapsed(section.id);
      title.setAttribute('aria-expanded', String(!cards.hidden));
      dropPoints.set(title, { position: start, sectionId: section.id, sectionName: name });
      group.append(title, cards);
      return group;
    });

    grid.replaceChildren(...groups);
    paintSelection();
    grid.scrollTop = scroll;
    const card = focusedSlide && visibleCards().find(item => item.dataset.sorterSlide === focusedSlide);
    const section = focusedSection && grid.querySelector<HTMLButtonElement>('[data-sorter-section="' + CSS.escape(focusedSection) + '"] > button');
    const nextFocus = card || section;
    if (nextFocus) nextFocus.focus({ preventScroll: !focus });
  }

  let boxSelection: { pointer: number; start: DOMPoint; toggle: boolean; before: Set<string>; box: HTMLElement } | undefined;
  function gridPoint(event: PointerEvent): DOMPoint {
    const bounds = grid.getBoundingClientRect();
    return new DOMPoint(
      Math.max(0, Math.min(grid.clientWidth, event.clientX - bounds.left)) + grid.scrollLeft,
      Math.max(0, Math.min(grid.clientHeight, event.clientY - bounds.top)) + grid.scrollTop,
    );
  }
  function finishBox(cancel = false): void {
    if (!boxSelection) return;
    const { box, before, pointer } = boxSelection;
    boxSelection = undefined;
    if (cancel) {
      selected.clear();
      for (const id of before) selected.add(id);
    } else if (!box.hidden) {
      const target = visibleCards().find(card => card.dataset.sorterSlide !== undefined && selected.has(card.dataset.sorterSlide));
      if (target?.dataset.sorterSlide) selection.pivot = target.dataset.sorterSlide;
      else delete selection.pivot;
      target?.focus({ preventScroll: true });
    }
    box.remove();
    if (grid.hasPointerCapture(pointer)) grid.releasePointerCapture(pointer);
    paintSelection();
  }
  grid.addEventListener('pointerdown', event => {
    if (busy || boxSelection || event.button !== 0 || !(event.target instanceof Element) || event.target.closest('button')) return;
    if (event.target === grid && event.clientX - grid.getBoundingClientRect().left >= grid.clientWidth) return;
    const box = element('div', 'office-slide-sorter-selection');
    box.hidden = true;
    box.setAttribute('aria-hidden', 'true');
    boxSelection = { pointer: event.pointerId, start: gridPoint(event), toggle: event.metaKey || event.ctrlKey,
      before: new Set(selected), box };
    grid.append(box);
    grid.setPointerCapture(event.pointerId);
  }, { signal });
  grid.addEventListener('pointermove', event => {
    if (boxSelection?.pointer !== event.pointerId) return;
    const { start, toggle, before, box } = boxSelection;
    const end = gridPoint(event);
    if (box.hidden && Math.hypot(end.x - start.x, end.y - start.y) < 4) return;
    const [left, top, right, bottom] = [Math.min(start.x, end.x), Math.min(start.y, end.y),
      Math.max(start.x, end.x), Math.max(start.y, end.y)];
    Object.assign(box.style, { left: left + 'px', top: top + 'px', width: (right - left) + 'px', height: (bottom - top) + 'px' });
    box.hidden = false;
    const bounds = box.getBoundingClientRect();
    selected.clear();
    if (toggle) for (const id of before) selected.add(id);
    for (const card of visibleCards()) {
      const rect = card.getBoundingClientRect();
      if (rect.right <= bounds.left || rect.left >= bounds.right || rect.bottom <= bounds.top || rect.top >= bounds.bottom) continue;
      const id = card.dataset.sorterSlide;
      if (id === undefined) continue;
      if (toggle && before.has(id)) selected.delete(id);
      else selected.add(id);
    }
    paintSelection();
  }, { signal });
  grid.addEventListener('pointerup', () => finishBox(), { signal });
  grid.addEventListener('lostpointercapture', () => finishBox(true), { signal });
  dialog.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || !boxSelection) return;
    event.preventDefault();
    finishBox(true);
  }, { signal });

  grid.addEventListener('keydown', event => {
    const items = visibleCards();
    const current = items.findIndex(item => item === event.target);
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') {
      event.preventDefault();
      for (const card of items) if (card.dataset.sorterSlide !== undefined) selected.add(card.dataset.sorterSlide);
      paintSelection();
    } else if (current >= 0 && ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) {
      event.preventDefault();
      const forward = event.key === 'ArrowRight' || event.key === 'ArrowDown';
      let next: HTMLButtonElement | undefined;
      if (event.key === 'ArrowUp' || event.key === 'ArrowDown') {
        const source = itemAt(items, current).getBoundingClientRect();
        const direction = forward ? 1 : -1;
        next = items.map(item => ({ item, rect: item.getBoundingClientRect() }))
          .filter(({ rect }) => (rect.top - source.top) * direction > 1)
          .sort((a, b) => (a.rect.top - b.rect.top) * direction || Math.abs(a.rect.left - source.left) - Math.abs(b.rect.left - source.left))[0]?.item;
      } else next = items[current + (forward ? 1 : -1)];
      next?.focus();
      if (event.shiftKey && next?.dataset.sorterSlide !== undefined) pick(next.dataset.sorterSlide, event);
    }
  }, { signal });

  document.body.append(dialog);
  dialog.showModal();
  refresh();
  return { dialog, refresh };
}
