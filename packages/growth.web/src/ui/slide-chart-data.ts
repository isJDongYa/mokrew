import { sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input } from './dom.js';
import type { Anchor } from './dom.js';
import { object, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';

type Column = { label: string; original: string[]; cells: HTMLInputElement[] };
type Series = { index: unknown; label: string; name: HTMLInputElement; category: Column; value: Column };

export function openSlideChartData(tools: OfficeTools, anchor: Anchor, chart: Fields,
  dispatch: (changes: Fields) => Promise<void>): void {
  const panel = element('div', 'menu form-popover office-slide-chart-editor');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', tools.label(['编辑图表数据', 'Edit chart data']));
  const form = element('form');
  const viewport = element('div', 'office-slide-chart-data-viewport');
  const table = element('table', 'office-slide-chart-data-grid');
  const head = table.createTHead(), names = head.insertRow(), kinds = head.insertRow(), body = table.createTBody();
  const columns: Column[] = [];
  const shared = new Map<string, Column>();
  const label = (caption: Caption) => tools.label(caption);
  const titleName = label(['标题', 'Title']);
  const title = chart.title ? input(titleName, stringValue(chart.title)) : undefined;
  const workbook = object(chart.sourceWorkbook).kind === 'embedded';
  const blank = element('th');
  blank.rowSpan = 2;
  names.append(blank);
  function column(raw: unknown, label: string, formula?: string): Column {
    const original = Array.isArray(raw) ? Array.from(raw, stringValue) : [];
    const area = formula ? sheetRange(formula) : undefined;
    const length = area ? area.end.row - area.start.row + area.end.column - area.start.column + 1 : original.length;
    while (original.length < length) original.push('');
    const track: Column = { label, original, cells: [] };
    columns.push(track);
    return track;
  }
  const series: Series[] = records(chart.series).map((item, index) => {
    const seriesName = label([`系列 ${index + 1}`, `Series ${index + 1}`]);
    const name = input(seriesName + ' · ' + label(['名称', 'Name']), stringValue(item.name));
    const source = stringValue(item.categoryFormula).toLowerCase();
    const present = source ? shared.get(source) : undefined;
    const category = present ?? column(item.categories, seriesName + ' · ' + label(['类目', 'Category']), source);
    if (source && !present) shared.set(source, category);
    const value = column(item.values, seriesName + ' · ' + label(['数值', 'Value']), stringValue(item.valueFormula));
    const header = element('th');
    header.scope = 'colgroup';
    header.colSpan = present ? 1 : 2;
    header.append(name);
    names.append(header);
    if (!present) {
      const caption = element('th', '', label(['类目', 'Category']));
      caption.scope = 'col';
      kinds.append(caption);
    }
    const caption = element('th', '', label(['数值', 'Value']));
    caption.scope = 'col';
    kinds.append(caption);
    return { index: item.index, label: seriesName, name, category, value };
  });
  const count = Math.max(1, ...columns.map(column => column.original.length));
  const valueColumns = new Set(series.map(item => item.value));
  function appendRow(index: number) {
    const row = body.insertRow();
    const counter = element('th', '', String(index + 1));
    counter.scope = 'row';
    row.append(counter);
    for (const [columnIndex, column] of columns.entries()) {
      const cell = input(column.label + ' · ' + (index + 1), column.original[index] ?? '');
      cell.dataset.chartRow = String(index);
      cell.dataset.chartColumn = String(columnIndex);
      if (valueColumns.has(column)) cell.inputMode = 'decimal';
      cell.disabled = workbook && index >= column.original.length;
      column.cells.push(cell);
      row.insertCell().append(cell);
    }
  }
  for (let i = 0; i < count; i++) appendRow(i);
  const footer = element('div', 'office-slide-chart-data-actions');
  const removeRow = button(label(['删除末行', 'Remove last row']), () => {
    if (body.rows.length <= 1) return;
    body.deleteRow(-1);
    for (const column of columns) column.cells.pop();
    removeRow.disabled = body.rows.length <= 1;
  }, 'minus');
  removeRow.disabled = body.rows.length <= 1;
  const addRow = button(label(['添加数据行', 'Add data row']), () => {
    appendRow(body.rows.length);
    removeRow.disabled = false;
    columns[0]?.cells.at(-1)?.focus();
  }, 'plus');
  if (!workbook) footer.append(addRow, removeRow);
  const cancel = button(label(['取消', 'Cancel']), () => tools.app.popups.close(), 'x');
  const apply = element('button', 'primary-button');
  apply.type = 'submit';
  apply.textContent = label(['应用', 'Apply']);
  footer.append(cancel, apply);
  const error = element('div', 'office-slide-chart-data-error');
  error.setAttribute('role', 'alert');
  if (title) form.append(field(titleName, title));
  viewport.append(table);
  form.append(viewport, error, footer);
  panel.append(form);

  function data(column: Column): string[] {
    const cells = column.cells.filter(cell => !cell.disabled).map(cell => cell.value);
    if (workbook) return cells;
    while (cells.length > 0 && cells.at(-1) === '') cells.pop();
    return cells;
  }
  form.addEventListener('submit', event => {
    event.preventDefault();
    error.textContent = '';
    const values: Fields[] = [];
    for (const item of series) {
      const categories = data(item.category);
      const numbers = data(item.value);
      const newValues = JSON.stringify(numbers) !== JSON.stringify(item.value.original);
      const newCategories = JSON.stringify(categories) !== JSON.stringify(item.category.original);
      if (newValues && numbers.some(value => !value.trim() || !Number.isFinite(Number(value)))) {
        error.textContent = label([`请为${item.label}输入有效数值`, `Enter a valid number in every value cell for ${item.label}`]);
        return;
      }
      if (!workbook && (newCategories || newValues) && categories.length && categories.length !== numbers.length) {
        error.textContent = label([`${item.label}的类目和数值数量必须一致`, `The category and value counts for ${item.label} must match`]);
        return;
      }
      values.push({ index: item.index, name: item.name.value,
        ...(newCategories ? { categories } : {}), ...(newValues ? { values: numbers.map(Number) } : {}) });
    }
    const changedTitle = title && title.value !== stringValue(chart.title) ? { title: title.value } : {};
    apply.disabled = true;
    cancel.disabled = true;
    tools.app.act(async () => {
      try {
        await dispatch({ ...changedTitle, series: values });
        if (panel.isConnected) tools.app.popups.close();
      } finally { apply.disabled = false; cancel.disabled = false }
    });
  });
  table.addEventListener('keydown', event => {
    const cell = event.target;
    if (!(cell instanceof HTMLInputElement) || !cell.dataset.chartRow || event.isComposing) return;
    const row = Number(cell.dataset.chartRow), column = Number(cell.dataset.chartColumn);
    const next = event.key === 'ArrowDown' ? columns[column]?.cells[row + 1]
      : event.key === 'ArrowUp' ? columns[column]?.cells[row - 1]
      : event.key === 'ArrowRight' && cell.selectionStart === cell.value.length ? columns[column + 1]?.cells[row]
      : event.key === 'ArrowLeft' && cell.selectionEnd === 0 ? columns[column - 1]?.cells[row] : undefined;
    if (!next || next.disabled) return;
    event.preventDefault();
    next.focus();
    next.select();
  });
  table.addEventListener('paste', event => {
    const cell = event.target;
    if (!(cell instanceof HTMLInputElement) || !cell.dataset.chartRow) return;
    const text = event.clipboardData?.getData('text/plain');
    if (!text || !/[\t\r\n]/u.test(text)) return;
    event.preventDefault();
    const row = Number(cell.dataset.chartRow), column = Number(cell.dataset.chartColumn);
    const lines = text.replace(/\r\n?/gu, '\n').replace(/\n$/u, '').split('\n');
    if (!workbook) while (body.rows.length < row + lines.length) appendRow(body.rows.length);
    for (const [dr, line] of lines.entries()) for (const [dc, value] of line.split('\t').entries()) {
      const target = columns[column + dc]?.cells[row + dr];
      if (target && !target.disabled) target.value = value;
    }
    removeRow.disabled = body.rows.length <= 1;
  });
  tools.app.popups.open(anchor instanceof HTMLElement ? anchor.getBoundingClientRect() : anchor, panel, true, true);
}
