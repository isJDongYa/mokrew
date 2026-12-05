import { button, element, icon, textButton } from './dom.js';
import { mountDocumentPages } from './document-pages.js';
import { slideSectionGroups } from './slide-navigation.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

type Page = { id: string; label: string; hidden: boolean };
type SlideView = { name: string; pages: Page[]; sections: Fields[]; width: number; height: number };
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
  return { dialog, name, local, signal: lifetime.signal };
}

export function openSlideCompanion(app: Workbench, options: {
  source: () => SlideView;
  active: number;
  key: string;
  canvas: (index: number) => HTMLElement;
  render: (index: number, navigate: (index: number) => void, canvas: HTMLElement, signal: AbortSignal) => void | Promise<void>;
  parent: AbortSignal;
}): SlideViewPanel {
  const { dialog, name, signal } = presentationWindow(app, 'office-slide-companion', ['演示文稿第二视图', 'Second presentation view'], options.parent);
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
    navigate = mountDocumentPages(app, viewport, toolbar, surfaces, {
      initial: start, signal: active, modeKey: options.key + ':companion:mode', defaultMode: 'single',
      slideSize: { width: width / 9525, height: height / 9525 },
      cancelObsoletePages: true,
      populate: (index, pageSignal) => options.render(index - 1, page => navigate(page), surfaces[index - 1]!, pageSignal),
      select(index) {
        partId = pages[index - 1]?.id;
        dialog.dataset.slideCompanionPage = String(index);
      },
    }).jump;
  }

  document.body.append(dialog);
  dialog.show();
  refresh();
  return { dialog, refresh };
}

export function openSlideSorter(app: Workbench, options: {
  source: () => SlideView;
  active: number;
  render: (index: number) => HTMLElement;
  navigate: (index: number) => void;
  apply: (commands: Fields[]) => Promise<void>;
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
  let pivot = first;
  const collapsed = new Set<string>();
  let observer: IntersectionObserver | undefined;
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
  signal.addEventListener('abort', () => observer?.disconnect(), { once: true });

  function visibleCards() {
    return [...grid.querySelectorAll<HTMLButtonElement>('.office-slide-sorter-cards:not([hidden]) > [data-sorter-slide]')];
  }

  function paintSelection() {
    const pages = options.source().pages.filter(page => selected.has(page.id));
    const shown = new Set(visibleCards().map(card => card.dataset.sorterSlide));
    const folded = pages.filter(page => !shown.has(page.id)).length;
    status.textContent = folded
      ? local(['已选择 ' + pages.length + ' 页，其中 ' + folded + ' 页已收起', pages.length + ' selected, ' + folded + ' in collapsed sections'])
      : local(['已选择 ' + pages.length + ' 页', pages.length + ' selected']);
    hide.disabled = busy || !pages.some(page => !page.hidden);
    show.disabled = busy || !pages.some(page => page.hidden);
    jump.disabled = busy || pages.length !== 1;
    for (const row of grid.querySelectorAll<HTMLElement>('[data-sorter-slide]')) {
      row.setAttribute('aria-selected', String(selected.has(row.dataset.sorterSlide!)));
    }
  }

  function pick(id: string, event: Pick<MouseEvent, 'shiftKey' | 'metaKey' | 'ctrlKey'>) {
    const additive = event.metaKey || event.ctrlKey;
    const visible = visibleCards().map(card => card.dataset.sorterSlide!);
    const previous = visible.indexOf(pivot ?? '');
    const index = visible.indexOf(id);
    if (index < 0) return;
    if (event.shiftKey && previous >= 0) {
      if (!additive) selected.clear();
      for (const slide of visible.slice(Math.min(index, previous), Math.max(index, previous) + 1)) selected.add(slide);
    } else if (additive && !event.shiftKey) {
      if (selected.has(id)) selected.delete(id);
      else selected.add(id);
      pivot = id;
    } else {
      if (!additive) selected.clear();
      selected.add(id);
      pivot = id;
    }
    paintSelection();
  }

  function toggleSection(id: string) {
    if (!collapsed.delete(id)) collapsed.add(id);
    const open = !collapsed.has(id);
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
    const commands = options.source().pages.filter(page => selected.has(page.id) && page.hidden !== hidden)
      .map(page => ({ kind: 'presentation.setSlideHidden', slideId: page.id, hidden }));
    if (!commands.length) return;
    busy = true;
    paintSelection();
    app.act(async () => {
      try { await options.apply(commands) }
      finally {
        busy = false;
        if (!signal.aborted) refresh();
      }
    });
  }

  function refresh() {
    if (signal.aborted) return;
    const { pages, sections } = options.source();
    const focused = document.activeElement instanceof HTMLElement && grid.contains(document.activeElement) ? document.activeElement : undefined;
    const focusedSlide = focused?.dataset.sorterSlide;
    const focusedSection = focused?.closest<HTMLElement>('[data-sorter-section]')?.dataset.sorterSection;
    const scroll = grid.scrollTop;
    observer?.disconnect();
    const painted = new IntersectionObserver(changes => {
      if (signal.aborted || observer !== painted) return;
      for (const { target, isIntersecting } of changes) {
        if (!isIntersecting || target.closest('.office-slide-sorter-cards[hidden]')) continue;
        painted.unobserve(target);
        const index = Number((target as HTMLElement).dataset.sorterIndex);
        if (!target.childElementCount && Number.isInteger(index)) target.append(options.render(index));
      }
    }, { root: grid, rootMargin: '120px' });
    observer = painted;

    const slideCard = (index: number) => {
      const page = pages[index]!;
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
      item.addEventListener('dblclick', () => {
        dialog.close();
        options.navigate(index + 1);
      });
      return item;
    };

    const groups = slideSectionGroups(pages.map(page => page.id), sections).map(({ section, indexes }) => {
      const cards = element('div', 'office-slide-sorter-cards');
      cards.append(...indexes.map(slideCard));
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
      title.disabled = !indexes.length;
      cards.hidden = !indexes.length || collapsed.has(section.id);
      title.setAttribute('aria-expanded', String(!cards.hidden));
      group.append(title, cards);
      return group;
    });

    grid.replaceChildren(...groups);
    paintSelection();
    grid.scrollTop = scroll;
    const card = focusedSlide && visibleCards().find(item => item.dataset.sorterSlide === focusedSlide);
    const section = focusedSection && grid.querySelector<HTMLButtonElement>('[data-sorter-section="' + CSS.escape(focusedSection) + '"] > button');
    const nextFocus = card || section;
    if (nextFocus) nextFocus.focus({ preventScroll: true });
  }

  grid.addEventListener('keydown', event => {
    const items = visibleCards();
    const current = items.findIndex(item => item === event.target);
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') {
      event.preventDefault();
      for (const card of items) selected.add(card.dataset.sorterSlide!);
      paintSelection();
    } else if (current >= 0 && ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) {
      event.preventDefault();
      const forward = event.key === 'ArrowRight' || event.key === 'ArrowDown';
      const next = items[Math.min(items.length - 1, Math.max(0, current + (forward ? 1 : -1)))];
      next?.focus();
      if (event.shiftKey && next) pick(next.dataset.sorterSlide!, event);
    }
  }, { signal });

  document.body.append(dialog);
  dialog.showModal();
  refresh();
  return { dialog, refresh };
}
