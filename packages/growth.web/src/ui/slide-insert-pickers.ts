import { button, element } from './dom.js';
import type { Anchor } from './dom.js';
import { numeric, object, records, solidColor, stringValue } from './office-ribbon.js';
import type { Fields, OfficeTools } from './office-ribbon.js';
import { slideShapeBounds } from './slide-canvas-controls.js';

export function openSlideLayoutPicker(tools: OfficeTools, anchor: Anchor, presentation: Fields, layouts: readonly Fields[],
  pick: (layoutPartPath: string) => void, options: { current?: string; blank?: Fields; fromFile?: () => void } = {}): void {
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
    if (options.current === partPath) entry.classList.add('office-slide-layout-current');
    const preview = element('span', 'office-slide-layout-preview');
    preview.setAttribute('aria-hidden', 'true');
    preview.style.aspectRatio = width + ' / ' + height;
    preview.style.backgroundColor = solidColor(object(layout.background).fill ?? layout.background) || '#fff';
    const shapes = records(layout.effectiveElements ?? layout.elements);
    for (const shape of shapes) {
      const bounds = slideShapeBounds(shape);
      const type = stringValue(object(shape.placeholder).type);
      if (!type || ['ftr', 'dt', 'sldNum'].includes(type) || !bounds.width || !bounds.height || shape.hidden) continue;
      const placeholder = element('span', 'office-slide-layout-placeholder');
      placeholder.dataset.layoutPlaceholder = type;
      Object.assign(placeholder.style, { left: bounds.x / width * 100 + '%', top: bounds.y / height * 100 + '%',
        width: bounds.width / width * 100 + '%', height: bounds.height / height * 100 + '%' });
      preview.append(placeholder);
    }
    entry.replaceChildren(preview, element('span', 'office-slide-layout-name', label));
    grid.append(entry);
  }
  if (options.blank) card(options.blank, '', tools.label(['空白', 'Blank']));
  for (const layout of layouts) {
    const part = stringValue(layout.partPath);
    if (part) card(layout, part, stringValue(layout.name) || part.split('/').at(-1)!);
  }
  panel.append(grid);
  if (options.fromFile) {
    const fromFile = button(tools.label(['从文稿插入幻灯片', 'Insert slides from presentation']), () => {
      tools.app.popups.close();
      options.fromFile?.();
    }, 'file-plus', 'office-slide-layout-file');
    fromFile.setAttribute('role', 'menuitem');
    panel.append(fromFile);
  }
  panel.addEventListener('keydown', event => {
    const entries = [...panel.querySelectorAll<HTMLButtonElement>('[role=menuitem]')];
    const index = entries.indexOf(document.activeElement as HTMLButtonElement);
    const columns = getComputedStyle(grid).gridTemplateColumns.split(' ').length;
    const offsets: Record<string, number> = { ArrowLeft: -1, ArrowRight: 1, ArrowUp: -columns, ArrowDown: columns };
    if (!(event.key in offsets) && event.key !== 'Home' && event.key !== 'End') return;
    event.preventDefault();
    const next = event.key === 'Home' ? 0 : event.key === 'End' ? entries.length - 1 : index + offsets[event.key]!;
    entries[Math.min(entries.length - 1, Math.max(0, next))]?.focus();
  });
  tools.app.popups.open(anchor, panel);
}

export function openSlideTablePicker(tools: OfficeTools, anchor: HTMLElement, insert: (rows: number, columns: number) => Promise<void>): void {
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
    ], values => insert(Number(values.rows), Number(values.columns)));
  }, 'table-2', 'office-slide-layout-file');
  panel.append(status, grid, more);
  select(0);
  tools.app.popups.open(anchor, panel);
}
