import { button, element, icon } from './dom.js';
import { object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { navigationItem } from './office-workbench.js';
import type { Workbench } from './web.js';

export function slideTitle(slide: Fields): string {
  const title = records(slide.elements).find(shape => ['title', 'ctrTitle'].includes(stringValue(object(shape.placeholder).type))
    && stringValue(shape.text).trim());
  return stringValue(title?.text).trim() || stringValue(slide.title ?? slide.name);
}

type SlideSection = { id: string; name: string; order: number };
type SlideSectionGroup = { section?: SlideSection; indexes: number[] };

export function slideSectionGroups(slideIds: readonly string[], sections: readonly Fields[]): SlideSectionGroup[] {
  const membership = new Map<string, SlideSection>();
  const empty: SlideSection[] = [];
  for (const [order, source] of sections.entries()) {
    const id = stringValue(source.id);
    if (!id || !Array.isArray(source.slideIds)) continue;
    const section = { id, name: stringValue(source.name), order };
    if (!source.slideIds.length) empty.push(section);
    for (const slide of source.slideIds) if (!membership.has(String(slide))) membership.set(String(slide), section);
  }
  const groups: SlideSectionGroup[] = [];
  let current: SlideSectionGroup | undefined;
  for (const [index, id] of slideIds.entries()) {
    const section = membership.get(id);
    if (!current || current.section !== section) {
      if (section) while (empty.length && empty[0]!.order < section.order) groups.push({ section: empty.shift()!, indexes: [] });
      current = { section, indexes: [] };
      groups.push(current);
    }
    current.indexes.push(index);
  }
  for (const section of empty) groups.push({ section, indexes: [] });
  return groups;
}

export function mountSlideNavigation(app: Workbench, pane: HTMLElement, target: HTMLElement, presentation: Fields, options: {
  key: string;
  current: () => number;
  jump: (index: number) => void;
  move?: (id: string, position: number) => void;
  activeSection?: () => string | undefined;
  selectSection?: (id: string) => void;
  thumbnail: (slide: Fields) => { paper: HTMLElement; render: (signal: AbortSignal) => Promise<void> };
  signal: AbortSignal;
}): void {
  const modeKey = options.key + ':navigator';
  const collapseKey = modeKey + ':collapsed';
  let mode = localStorage.getItem(modeKey) === 'outline' ? 'outline' : 'thumbnails';
  const collapsed = new Set<string>();
  try {
    const saved: unknown = JSON.parse(localStorage.getItem(collapseKey) ?? '[]');
    if (Array.isArray(saved)) for (const id of saved) if (typeof id === 'string') collapsed.add(id);
  } catch { /* Default to expanded sections. */ }
  const local = (zh: string, en: string) => officeLabel(app, [zh, en]);
  const modes = element('div', 'office-slide-nav-modes');
  modes.setAttribute('role', 'group');
  modes.setAttribute('aria-label', local('幻灯片导航方式', 'Slide navigation mode'));
  const thumbnails = button(local('缩略图', 'Thumbnails'), () => changeMode('thumbnails'));
  const outline = button(local('大纲', 'Outline'), () => changeMode('outline'));
  modes.append(thumbnails, outline);
  const rows = element('div', 'office-slide-nav-rows');
  target.append(modes, rows);
  const slides = records(presentation.slides);
  let dragging: { id: string; index: number } | undefined;
  const groups = slideSectionGroups(slides.map(slide => stringValue(slide.id)), records(presentation.sections));
  const preview = new WeakMap<Element, () => void>();
  let thumbnailsRender: AbortController | undefined;
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) if (entry.isIntersecting && entry.target.isConnected) {
      observer.unobserve(entry.target);
      preview.get(entry.target)?.();
      preview.delete(entry.target);
    }
  }, { root: pane, rootMargin: '100px 0px' });
  options.signal.addEventListener('abort', () => observer.disconnect(), { once: true });

  function changeMode(next: 'thumbnails' | 'outline'): void {
    if (mode === next) return;
    mode = next;
    localStorage.setItem(modeKey, mode);
    render();
  }

  function render(): void {
    observer.disconnect();
    thumbnailsRender?.abort();
    thumbnailsRender = new AbortController();
    const signal = AbortSignal.any([options.signal, thumbnailsRender.signal]);
    rows.replaceChildren();
    thumbnails.setAttribute('aria-pressed', String(mode === 'thumbnails'));
    outline.setAttribute('aria-pressed', String(mode === 'outline'));
    function appendSection(section: SlideSection, isEmpty: boolean): HTMLDivElement {
      const { id, name } = section;
      const header = button(name || local('未命名节', 'Untitled section'), () => {
        options.selectSection?.(id);
        if (!isEmpty) {
          if (!collapsed.delete(id)) collapsed.add(id);
          localStorage.setItem(collapseKey, JSON.stringify([...collapsed]));
          syncSection(id);
        }
      }, undefined, 'office-slide-section-title');
      header.prepend(icon(isEmpty ? 'folder' : 'chevron-right'));
      header.dataset.slideSection = id;
      if (options.activeSection?.() === id) header.setAttribute('aria-current', 'true');
      const body = element('div', 'office-slide-nav-rows');
      rows.append(header, body);
      if (isEmpty) body.hidden = true;
      else syncSection(id);
      return body;
    }
    function syncSection(id: string): void {
      const open = !collapsed.has(id);
      for (const header of rows.querySelectorAll<HTMLButtonElement>('[data-slide-section]')) if (header.dataset.slideSection === id) {
        header.setAttribute('aria-expanded', String(open));
        (header.nextElementSibling as HTMLElement).hidden = !open;
      }
    }
    function appendSlide(index: number, group: HTMLElement): void {
      const slide = slides[index]!;
      const thumbnail = mode === 'thumbnails' ? options.thumbnail(slide) : undefined;
      const name = slideTitle(slide) || String(index + 1);
      const row = navigationItem(name, String(index + 1), () => options.jump(index + 1), thumbnail?.paper);
      row.dataset.slideNumber = String(index + 1);
      if (thumbnail && options.move && typeof slide.id === 'string') {
        const id = slide.id;
        row.draggable = true;
        row.addEventListener('dragstart', event => {
          dragging = { id, index };
          if (event.dataTransfer) {
            event.dataTransfer.effectAllowed = 'move';
            event.dataTransfer.setData('text/plain', name);
          }
        });
        row.addEventListener('dragend', () => { dragging = undefined; clearDrop() });
        row.addEventListener('dragover', event => {
          if (!dragging || dragging.id === id) return;
          event.preventDefault();
          if (event.dataTransfer) event.dataTransfer.dropEffect = 'move';
          clearDrop();
          row.dataset.slideDrop = dragging.index < index ? 'after' : 'before';
        });
        row.addEventListener('dragleave', () => { delete row.dataset.slideDrop });
        row.addEventListener('drop', event => {
          if (!dragging || dragging.id === id) return;
          event.preventDefault();
          const source = dragging;
          dragging = undefined;
          clearDrop();
          options.move?.(source.id, index);
        });
      }
      if (index === options.current()) row.setAttribute('aria-current', 'page');
      if (slide.hidden) {
        row.setAttribute('aria-label', name + ' · ' + app.tr('slideHidden'));
        if (!thumbnail) {
          const marker = icon('eye-off');
          marker.title = app.tr('slideHidden');
          marker.classList.add('office-slide-hidden');
          row.append(marker);
        }
      }
      if (thumbnail) {
        const entry = element('div', 'office-slide-thumbnail-entry');
        const retry = button(local('重试第 ' + (index + 1) + ' 页缩略图', 'Retry thumbnail ' + (index + 1)), paint,
          'rotate-cw', 'office-slide-thumbnail-retry');
        retry.hidden = true;
        entry.append(row, retry);
        group.append(entry);
        function paint(): void {
          if (signal.aborted || !entry.isConnected) return;
          retry.hidden = true;
          entry.dataset.thumbnailStatus = 'loading';
          thumbnail!.paper.replaceChildren();
          void thumbnail!.render(signal).then(() => {
            if (!signal.aborted) entry.dataset.thumbnailStatus = 'ready';
          }, () => {
            if (signal.aborted) return;
            entry.dataset.thumbnailStatus = 'error';
            retry.hidden = false;
          });
        }
        preview.set(thumbnail.paper, paint);
        observer.observe(thumbnail.paper);
      } else group.append(row);
    }
    if (mode === 'outline') {
      for (const index of slides.keys()) appendSlide(index, rows);
      return;
    }
    for (const { section, indexes } of groups) {
      const group = section ? appendSection(section, indexes.length === 0) : rows;
      for (const index of indexes) appendSlide(index, group);
    }
  }
  function clearDrop(): void {
    for (const row of rows.querySelectorAll<HTMLElement>('[data-slide-drop]')) delete row.dataset.slideDrop;
  }
  render();
}
