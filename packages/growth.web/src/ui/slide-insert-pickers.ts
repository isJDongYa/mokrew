import { button, element } from './dom.js';
import type { Anchor } from './dom.js';
import type { PptxPlaceholderContent } from '@mokrew/document/drawing/pptx-placeholders';
import { numeric, object, officeLabel, records, solidColor, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';
import { slideShapeBounds } from './slide-canvas-controls.js';
import { mountSlideStyleGallery, slideStyleThumbnail } from './slide-style-gallery.js';
import type { OfficeView } from './office-workbench.js';
import type { Workbench } from './web.js';

export function openSlideImportPicker(app: Workbench, options: {
  source: string; destination: string; pages: readonly { title: string; hidden: boolean; sourceLayout: string; destinationLayout: string }[];
  signal: AbortSignal; render: (index: number, frame: HTMLElement, signal: AbortSignal) => void;
  apply: (pages: readonly number[], theme: 'source' | 'destination') => Promise<void>; closed: () => void;
}): void {
  const local = (caption: Caption) => officeLabel(app, caption);
  const title = local(['从文稿插入幻灯片', 'Insert slides from presentation']);
  const dialog = element('dialog', 'office-slide-sorter office-slide-import-dialog');
  dialog.setAttribute('aria-label', title);
  const lifetime = new AbortController();
  const header = element('header', 'pane-header');
  header.append(element('strong', '', title));
  const destination = element('div', 'office-slide-import-destination');
  destination.append(element('strong', '', options.source), element('span', '', options.destination));
  const grid = element('div', 'office-slide-sorter-grid');
  const cards = element('div', 'office-slide-sorter-cards');
  grid.append(cards);
  const selected = new Set<number>();
  const buttons: HTMLButtonElement[] = [];
  const footer = element('footer', 'office-slide-import-footer');
  const theme = element('select');
  const themeLabel = local(['主题', 'Theme']);
  theme.setAttribute('aria-label', themeLabel);
  theme.append(new Option(local(['采用目标主题', 'Use destination theme']), 'destination'),
    new Option(local(['保留源主题', 'Keep source theme']), 'source'));
  const status = element('span', 'office-slide-import-count');
  status.setAttribute('role', 'status');
  const error = element('p', 'office-slide-import-error');
  error.setAttribute('role', 'alert');
  let applying = false;
  const finish = () => {
    if (lifetime.signal.aborted) return;
    lifetime.abort();
    observer.disconnect();
    dialog.remove();
    options.closed();
  };
  const close = () => { dialog.close(); finish() };
  const cancel = button(app.tr('cancel'), close);
  const apply = button(local(['插入', 'Insert']), () => app.act(async () => {
    if (!selected.size || applying) return;
    applying = true;
    error.textContent = '';
    sync();
    try {
      await options.apply([...selected].sort((a, b) => a - b), theme.value === 'source' ? 'source' : 'destination');
      close();
    } catch (failure) {
      error.textContent = failure instanceof Error ? failure.message : String(failure);
    } finally { applying = false; sync() }
  }), undefined, 'primary-button');
  const selectAll = button(local(['全选', 'Select all']), () => {
    if (selected.size === buttons.length) selected.clear();
    else buttons.forEach((_, index) => selected.add(index + 1));
    sync();
  });
  function sync(): void {
    const allSelected = selected.size === buttons.length;
    selectAll.textContent = local(allSelected ? ['清除选择', 'Clear selection'] : ['全选', 'Select all']);
    selectAll.setAttribute('aria-label', selectAll.textContent);
    status.textContent = local([`已选择 ${selected.size} 页`, `${selected.size} slides selected`]);
    for (const [index, control] of buttons.entries()) {
      control.setAttribute('aria-pressed', String(selected.has(index + 1)));
      const page = options.pages[index]!;
      const match = theme.value === 'source' ? page.sourceLayout : page.destinationLayout;
      const description = control.querySelector<HTMLElement>('[data-import-layout]')!;
      description.textContent = match;
      control.title = match;
      control.disabled = applying;
    }
    apply.disabled = applying || !selected.size;
    theme.disabled = cancel.disabled = selectAll.disabled = applying;
    dialog.toggleAttribute('aria-busy', applying);
  }
  const observer = new IntersectionObserver(entries => {
    for (const entry of entries) {
      if (!entry.isIntersecting || lifetime.signal.aborted) continue;
      observer.unobserve(entry.target);
      const card = entry.target as HTMLButtonElement;
      const frame = card.querySelector<HTMLElement>('.office-slide-sorter-card-preview');
      if (frame) options.render(Number(card.dataset.importSlideNumber) - 1, frame, lifetime.signal);
    }
  }, { root: grid, rootMargin: '64px' });
  for (const [index, page] of options.pages.entries()) {
    const number = index + 1;
    const caption = local([page.title ? `第 ${number} 页 · ${page.title}` : `第 ${number} 页`, page.title ? `Slide ${number} · ${page.title}` : `Slide ${number}`])
      + (page.hidden ? ' · ' + app.tr('slideHidden') : '');
    const card = button(caption, () => {
      if (selected.has(number)) selected.delete(number);
      else selected.add(number);
      sync();
    }, undefined, 'office-slide-sorter-card office-slide-import-card');
    card.dataset.importSlideNumber = String(number);
    const preview = element('span', 'office-slide-sorter-card-preview');
    preview.setAttribute('aria-hidden', 'true');
    const description = element('small');
    description.dataset.importLayout = '';
    description.style.cssText = 'display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-weight:400';
    const text = element('span', '', caption);
    text.append(description);
    card.replaceChildren(preview, text);
    cards.append(card);
    buttons.push(card);
    observer.observe(card);
  }
  theme.addEventListener('change', sync, { signal:lifetime.signal });
  footer.append(selectAll, status, theme, cancel, apply);
  dialog.addEventListener('cancel', event => {
    event.preventDefault();
    if (!applying) close();
  });
  dialog.addEventListener('close', finish, { once: true });
  options.signal.addEventListener('abort', close, { once: true, signal: lifetime.signal });
  sync();
  dialog.append(header, destination, grid, error, footer);
  document.body.append(dialog);
  dialog.showModal();
  buttons[0]?.focus({ preventScroll: true });
}

export const slideContentInsertions = {
  table: { caption: ['表格', 'Table'], icon: 'table-2', kind: 'presentation.addTable' },
  chart: { caption: ['图表', 'Chart'], icon: 'chart-column', kind: 'presentation.addChart' },
  picture: { caption: ['图片', 'Picture'], icon: 'image-plus', kind: 'presentation.addImage' },
  video: { caption: ['视频', 'Video'], icon: 'video', kind: 'presentation.addVideo' },
  audio: { caption: ['音频', 'Audio'], icon: 'audio-lines', kind: 'presentation.addAudio' },
} as const satisfies Record<PptxPlaceholderContent, { caption: Caption; icon: string; kind: string }>;

export function openSlideContentPicker(view: OfficeView, anchor: HTMLElement, type: PptxPlaceholderContent,
  insert: (command: Fields) => void | Promise<void>): void {
  const { tools } = view;
  const { kind, caption } = slideContentInsertions[type];
  if (type === 'table') {
    openSlideTablePicker(tools, anchor, (rows, columns) => insert({ kind, rows, columns }));
    return;
  }
  if (type === 'chart') {
    const field = (id: string, label: Caption, value = '') => ({ id, label: tools.label(label), value });
    tools.app.form(anchor, [
      { ...field('type', ['类型', 'Type'], 'bar'), options: [
        { value: 'bar', label: tools.label(['柱状图', 'Column']) },
        { value: 'line', label: tools.label(['折线图', 'Line']) },
        { value: 'pie', label: tools.label(['饼图', 'Pie']) },
      ] },
      field('title', ['标题', 'Title']), field('seriesName', ['系列名称', 'Series name']),
      field('categories', ['类目（逗号分隔）', 'Categories (comma-separated)'], 'A,B,C'),
      field('values', ['数值（逗号分隔）', 'Values (comma-separated)'], '1,2,3'),
    ], values => insert({ kind, chartType: values.type, title: values.title,
      series: [{ name: values.seriesName || values.title || 'Series 1',
        categories: values.categories?.split(','), values: values.values?.split(',').map(Number) }] }));
    return;
  }
  const extensions = type === 'picture' ? ['png', 'jpg', 'jpeg', 'gif'] : type === 'video' ? ['mp4', 'webm'] : ['mp3', 'wav', 'm4a'];
  view.file(caption, anchor, extensions, async data => {
    await insert({ kind, name: data.name, mimeType: data.mime, dataBase64: data.base64, ...(type === 'picture' ? { fitImage: true } : {}) });
  });
}

export function openSlideLayoutPicker(tools: OfficeTools, anchor: Anchor, presentation: Fields, layouts: readonly Fields[],
  pick: (layoutPartPath: string) => void,
  options: { current?: string; blank?: Fields; fromFile?: () => void; nested?: boolean; onClose?: () => void } = {}): void {
  const panel = element('div', 'menu office-slide-layout-picker');
  panel.setAttribute('role', 'menu');
  panel.setAttribute('aria-label', tools.label(['选择幻灯片版式', 'Choose a slide layout']));
  const grid = element('div', 'office-slide-layout-options');
  const size = object(presentation.slideSize);
  const width = numeric(size.width) || 12_192_000, height = numeric(size.height) || 6_858_000;
  function card(layout: Fields, partPath: string, label: string) {
    const entry = button(label, () => {
      tools.app.popups.close();
      pick(partPath);
    }, undefined, 'office-slide-layout-option');
    entry.setAttribute('role', 'menuitem');
    entry.dataset.layoutPart = partPath;
    if (options.current === partPath) {
      entry.classList.add('office-slide-layout-current');
      entry.setAttribute('aria-current', 'true');
    }
    const preview = element('span', 'office-slide-layout-preview');
    preview.setAttribute('aria-hidden', 'true');
    preview.style.aspectRatio = width + ' / ' + height;
    preview.style.backgroundColor = solidColor(object(layout.background).fill ?? layout.background) || '#fff';
    slideStyleThumbnail(preview, () => {
      for (const shape of records(layout.effectiveElements ?? layout.elements)) {
        const bounds = slideShapeBounds(shape);
        const type = stringValue(object(shape.placeholder).type);
        if (!type || ['ftr', 'dt', 'sldNum'].includes(type) || !bounds.width || !bounds.height || shape.hidden) continue;
        const placeholder = element('span', 'office-slide-layout-placeholder');
        placeholder.dataset.layoutPlaceholder = type;
        Object.assign(placeholder.style, { left: bounds.x / width * 100 + '%', top: bounds.y / height * 100 + '%',
          width: bounds.width / width * 100 + '%', height: bounds.height / height * 100 + '%' });
        preview.append(placeholder);
      }
    });
    entry.replaceChildren(preview, element('span', 'office-slide-layout-name', label));
    return entry;
  }
  const cards = options.blank ? [card(options.blank, '', tools.label(['空白', 'Blank']))] : [];
  for (const layout of layouts) {
    const part = stringValue(layout.partPath);
    if (part) cards.push(card(layout, part, stringValue(layout.name) || part.split('/').at(-1)!));
  }
  mountSlideStyleGallery(tools.app, panel, grid, cards, 9);
  if (options.fromFile) {
    const fromFile = button(tools.label(['从文稿插入幻灯片', 'Insert slides from presentation']), () => {
      tools.app.popups.close();
      options.fromFile?.();
    }, 'file-plus', 'office-slide-layout-file');
    fromFile.setAttribute('role', 'menuitem');
    panel.append(fromFile);
  }
  panel.addEventListener('keydown', event => {
    const entries = [...panel.querySelectorAll<HTMLButtonElement>('[role=menuitem]:not([hidden])')];
    const index = entries.indexOf(document.activeElement as HTMLButtonElement);
    const columns = getComputedStyle(grid).gridTemplateColumns.split(' ').length;
    const offsets: Record<string, number> = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columns, ArrowDown: columns };
    if (!(event.key in offsets) && event.key !== 'Home' && event.key !== 'End') return;
    event.preventDefault();
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? entries.length - 1 : index + offsets[event.key]!;
    entries[Math.min(entries.length - 1, Math.max(0, next))]?.focus();
  });
  tools.app.popups.open(anchor, panel, !options.nested, false, 'bottom', options.onClose);
}

export function openSlideTablePicker(tools: OfficeTools, anchor: HTMLElement, insert: (rows: number, columns: number) => void | Promise<void>): void {
  const panel = element('div', 'menu office-slide-table-picker');
  const label = (rows: number, cols: number) => tools.label([`${rows} 行 × ${cols} 列`, `${rows} rows × ${cols} columns`]);
  const status = element('div', 'office-slide-table-size', label(1, 1));
  status.setAttribute('role', 'status');
  const grid = element('div', 'office-slide-table-grid');
  grid.setAttribute('role', 'group');
  grid.setAttribute('aria-label', tools.label(['选取表格行列数', 'Choose table rows and columns']));
  const rowCount = 8, columnCount = 10;
  const cells: HTMLButtonElement[] = [];
  let active = 0;
  const select = (index: number, focus = false) => {
    active = index;
    const atRow = Math.floor(index / columnCount), atColumn = index % columnCount;
    for (const [i, cell] of cells.entries()) {
      cell.tabIndex = i === index ? 0 : -1;
      cell.classList.toggle('office-slide-table-chosen', Math.floor(i / columnCount) <= atRow && i % columnCount <= atColumn);
    }
    status.textContent = label(atRow + 1, atColumn + 1);
    if (focus) cells[index]?.focus();
  };
  for (let index = 0; index < rowCount * columnCount; index++) {
    const row = Math.floor(index / columnCount) + 1, column = index % columnCount + 1;
    const cell = button(label(row, column), () => {
      tools.app.popups.close();
      tools.app.act(() => insert(row, column));
    }, undefined, 'office-slide-table-choice');
    cell.replaceChildren();
    cell.dataset.rows = String(row);
    cell.dataset.columns = String(column);
    cell.addEventListener('pointerenter', () => select(index));
    cell.addEventListener('focus', () => select(index));
    cells.push(cell);
    grid.append(cell);
  }
  grid.addEventListener('keydown', event => {
    const offsets: Record<string, number> = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columnCount, ArrowDown: columnCount };
    const step = offsets[event.key];
    if (step === undefined) return;
    event.preventDefault();
    select(Math.max(0, Math.min(cells.length - 1, active + step)), true);
  });
  const more = button(tools.label(['自定义行列数', 'Custom rows and columns']), () => {
    const position = anchor.getBoundingClientRect();
    tools.app.popups.close();
    tools.app.form(position, [
      { id: 'rows', label: tools.label(['行数', 'Rows']), type: 'number', value: '3' },
      { id: 'columns', label: tools.label(['列数', 'Columns']), type: 'number', value: '3' },
    ], values => {
      const rows = Number(values.rows), columns = Number(values.columns);
      if (![rows, columns].every(value => Number.isSafeInteger(value) && value > 0)) {
        throw new RangeError(tools.label(['行数和列数须为正整数', 'Rows and columns must be positive integers']));
      }
      return insert(rows, columns);
    });
  }, 'table-2', 'office-slide-layout-file');
  panel.append(status, grid, more);
  select(0);
  tools.app.popups.open(anchor, panel);
}
