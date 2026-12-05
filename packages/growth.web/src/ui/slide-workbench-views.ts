import { button, element, textButton } from './dom.js';
import { mountDocumentPages } from './document-pages.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

type Page = { id: string; label: string; hidden: boolean };
type SlideView = { name: string; pages: Page[]; width: number; height: number };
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
  render: (index: number, navigate: (index: number) => void, canvas: HTMLElement, signal: AbortSignal) => void;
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
      populate(index) {
        const surface = surfaces[index - 1]!;
        if (!surface.childElementCount) options.render(index - 1, page => navigate(page), surface, active);
      },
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

  function paintSelection() {
    const pages = options.source().pages.filter(page => selected.has(page.id));
    status.textContent = local(['已选择 ' + pages.length + ' 页', pages.length + ' selected']);
    hide.disabled = busy || !pages.some(page => !page.hidden);
    show.disabled = busy || !pages.some(page => page.hidden);
    jump.disabled = busy || pages.length !== 1;
    for (const row of grid.querySelectorAll<HTMLElement>('[data-sorter-slide]')) {
      row.setAttribute('aria-selected', String(selected.has(row.dataset.sorterSlide!)));
    }
  }

  function pick(pages: Page[], index: number, event: MouseEvent) {
    const id = pages[index]!.id;
    const previous = pages.findIndex(page => page.id === pivot);
    if (event.shiftKey && previous >= 0) {
      if (!event.metaKey && !event.ctrlKey) selected.clear();
      for (const page of pages.slice(Math.min(index, previous), Math.max(index, previous) + 1)) selected.add(page.id);
    } else if (event.metaKey || event.ctrlKey) {
      if (selected.has(id)) selected.delete(id);
      else selected.add(id);
      pivot = id;
    } else {
      selected.clear();
      selected.add(id);
      pivot = id;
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
    const { pages } = options.source();
    observer?.disconnect();
    const painted = new IntersectionObserver(changes => {
      if (signal.aborted || observer !== painted) return;
      for (const { target, isIntersecting } of changes) {
        if (!isIntersecting) continue;
        painted.unobserve(target);
        const index = Number((target as HTMLElement).dataset.sorterIndex);
        if (!target.childElementCount && Number.isInteger(index)) target.append(options.render(index));
      }
    }, { root: grid, rootMargin: '120px' });
    observer = painted;
    const buttons = pages.map((page, index) => {
      const item = button(String(index + 1) + ' ' + page.label, event => pick(pages, index, event), undefined, 'office-slide-sorter-card');
      item.textContent = '';
      item.setAttribute('role', 'option');
      item.dataset.sorterSlide = page.id;
      item.dataset.hiddenSlide = String(page.hidden);
      const frame = element('span', 'office-slide-sorter-card-preview');
      frame.dataset.sorterIndex = String(index);
      frame.setAttribute('aria-hidden', 'true');
      observer!.observe(frame);
      const subtitle = element('span', '', String(index + 1) + ' · ' + page.label);
      if (page.hidden) subtitle.append(element('small', 'muted', local(['已隐藏', 'Hidden'])));
      item.append(frame, subtitle);
      item.addEventListener('dblclick', () => {
        dialog.close();
        options.navigate(index + 1);
      });
      return item;
    });
    grid.replaceChildren(...buttons);
    paintSelection();
  }

  grid.addEventListener('keydown', event => {
    const items = [...grid.querySelectorAll<HTMLButtonElement>('[data-sorter-slide]')];
    const current = items.findIndex(item => item === event.target);
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'a') {
      event.preventDefault();
      for (const page of options.source().pages) selected.add(page.id);
      paintSelection();
    } else if (current >= 0 && ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) {
      event.preventDefault();
      const forward = event.key === 'ArrowRight' || event.key === 'ArrowDown';
      const next = Math.min(items.length - 1, Math.max(0, current + (forward ? 1 : -1)));
      items[next]?.focus();
      if (event.shiftKey) items[next]?.dispatchEvent(new MouseEvent('click', { shiftKey: true }));
    }
  }, { signal });

  document.body.append(dialog);
  dialog.showModal();
  refresh();
  return { dialog, refresh };
}
