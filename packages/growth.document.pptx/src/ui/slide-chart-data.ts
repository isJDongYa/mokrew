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
import { slideValues } from './slide-inputs.js';
import { sheetRange, sheetSeriesCell } from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Anchor } from '@mokrew/workbench/ui/elements';
import { renderOfficeChart } from '@mokrew/document/ui/office-chart';
import { optionalField, isList, itemAt, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Column = { label: string; original: string[]; cells: HTMLInputElement[]; area: ReturnType<typeof sheetRange> };
type Series = { index: number; label: string; name: HTMLInputElement; category: Column; value: Column; sizes?: Column };
type ChartDataOptions = {
  theme: Fields;
  restoreFocus: () => void;
  closed: () => void;
  apply?: (changes: Fields) => Promise<void>;
};

export function openSlideChartData(tools: OfficeTools<SlideCommand>, anchor: Anchor, chart: Fields,
  options: ChartDataOptions): () => void {
  const panel = element('div', 'menu form-popover office-slide-chart-editor');
  const label = (caption: Caption) => tools.label(caption);
  const caption = label(options.apply ? ['编辑图表数据', 'Edit chart data'] : ['查看图表数据源', 'View chart data source']);
  panel.setAttribute('aria-label', caption);
  panel.dataset.chartShape = stringValue(chart.id);
  const source = object(chart.sourceWorkbook);
  const workbook = source.kind === 'embedded';
  const linked = source.kind === 'external';
  const sourceCaption = label(linked ? ['外部工作簿', 'External workbook'] : workbook
    ? ['嵌入工作簿', 'Embedded workbook'] : source.kind === 'missing'
      ? ['工作簿位置不可用', 'Workbook location unavailable'] : ['图表内的数据', 'Data stored in the chart']);
  const preview = element('div', 'office-slide-chart-data-preview');
  preview.append(renderOfficeChart(chart, options.theme));
  const chartName = stringValue(chart.title) || stringValue(chart.name);
  if (chartName) panel.append(element('h3', 'office-slide-chart-data-heading', chartName));
  let previewFrame = 0;
  const show = () => tools.app.popups.dialog(anchor instanceof HTMLElement ? anchor.getBoundingClientRect() : anchor,
    panel, () => {
      cancelAnimationFrame(previewFrame);
      options.closed();
      if (document.activeElement === document.body || panel.contains(document.activeElement)) queueMicrotask(() => {
        if (document.activeElement === document.body) options.restoreFocus();
      });
    });
  const applyChanges = options.apply;
  if (!applyChanges) {
    const location = stringValue(linked ? source.target : source.partPath);
    if (location) {
      const address = input(sourceCaption, location);
      address.readOnly = true;
      panel.append(field(sourceCaption, address));
    } else panel.append(element('p', 'office-slide-chart-data-source', sourceCaption));
    panel.append(preview, button(label(['关闭', 'Close']), () => tools.app.popups.close(true), undefined, 'flat-button'));
    return show();
  }
  const plots = records(chart.plots);
  if (plots.some(p=>p.editableValues)) {
    panel.append(preview);
    literalChartValues(tools,panel,chart,options.theme,preview,applyChanges);
    return show();
  }
  const location = element('p', 'office-slide-chart-data-source', sourceCaption);
  location.setAttribute('aria-live', 'polite');
  panel.append(location, preview);
  const form = element('form');
  const viewport = element('div', 'office-slide-chart-data-viewport');
  const table = element('table', 'office-slide-chart-data-grid');
  const head = table.createTHead(), names = head.insertRow(), kinds = head.insertRow(), body = table.createTBody();
  const columns: Column[] = [];
  const shared = new Map<string, Column>();
  const titleName = label(['标题', 'Title']);
  const title = chart.title ? input(titleName, stringValue(chart.title)) : undefined;
  const blank = element('th');
  blank.rowSpan = 2;
  names.append(blank);
  function column(raw: unknown, label: string, formula?: string): Column {
    const original = isList(raw) ? Array.from(raw, stringValue) : [];
    const area = formula ? sheetRange(formula) : undefined;
    const length = area ? area.end.row - area.start.row + area.end.column - area.start.column + 1 : original.length;
    while (original.length < length) original.push('');
    const track: Column = { label, original, cells: [], area };
    columns.push(track);
    return track;
  }
  const xy = chart.chartType === 'bubble' || chart.chartType === 'scatter';
  const categoryTitle = label(xy ? ['X 值', 'X value'] : ['类目', 'Category']);
  const valueTitle = label(xy ? ['Y 值', 'Y value'] : ['数值', 'Value']);
  const sizeTitle = label(['气泡大小', 'Bubble size']);
  const originalSeries = records(chart.series);
  const series: Series[] = originalSeries.map((item, index) => {
    const seriesName = label([`系列 ${index + 1}`, `Series ${index + 1}`]);
    const name = input(seriesName + ' · ' + label(['名称', 'Name']), stringValue(item.name));
    const formula = stringValue(item.categoryFormula);
    const source = formula.toLowerCase();
    const present = source ? shared.get(source) : undefined;
    const category = present ?? column(xy ? item.xValues : item.categories, seriesName + ' · ' + categoryTitle, formula);
    if (source && !present) shared.set(source, category);
    const value = column(item.values, seriesName + ' · ' + valueTitle, stringValue(item.valueFormula));
    const sizes = chart.chartType === 'bubble'
      ? column(item.bubbleSizes, seriesName + ' · ' + sizeTitle, stringValue(item.bubbleFormula)) : undefined;
    const header = element('th');
    header.scope = 'colgroup';
    header.colSpan = (present ? 1 : 2) + (sizes ? 1 : 0);
    header.append(name);
    names.append(header);
    for (const title of [...(present ? [] : [categoryTitle]), valueTitle, ...(sizes ? [sizeTitle] : [])]) {
      const caption = element('th', '', title);
      caption.scope = 'col';
      kinds.append(caption);
    }
    return { index: typeof item.index === 'number' ? item.index : index, label: seriesName, name, category, value, ...optionalField('sizes', sizes) };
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
      const binding = workbook && sheetSeriesCell(column.area, index);
      if (binding) {
        cell.dataset.sourceAddress = binding.sheet + '!' + binding.reference;
        cell.title = cell.dataset.sourceAddress;
      }
      if (xy || valueColumns.has(column)) cell.inputMode = 'decimal';
      cell.disabled = workbook && index >= column.original.length;
      column.cells.push(cell);
      row.insertCell().append(cell);
    }
  }
  for (let i = 0; i < count; i++) appendRow(i);
  form.addEventListener('focusin', event => {
    const address = event.target instanceof HTMLInputElement && event.target.dataset.sourceAddress;
    location.textContent = address ? sourceCaption + ' · ' + address : sourceCaption;
  });
  const footer = element('div', 'office-slide-chart-data-actions');
  const removeRow = button(label(['删除末行', 'Remove last row']), () => {
    if (body.rows.length <= 1) return;
    body.deleteRow(-1);
    for (const column of columns) column.cells.pop();
    removeRow.disabled = body.rows.length <= 1;
    queuePreview();
  }, 'minus');
  removeRow.disabled = body.rows.length <= 1;
  const addRow = button(label(['添加数据行', 'Add data row']), () => {
    appendRow(body.rows.length);
    removeRow.disabled = false;
    columns[0]?.cells.at(-1)?.focus();
    queuePreview();
  }, 'plus');
  if (!workbook) footer.append(addRow, removeRow);
  const cancel = button(label(['取消', 'Cancel']), () => tools.app.popups.close(true), undefined, 'flat-button');
  const apply = element('button', 'primary-button');
  apply.type = 'submit';
  apply.textContent = label(['应用', 'Apply']);
  footer.append(cancel, apply);
  const error = element('div', 'office-slide-chart-data-error');
  error.setAttribute('role', 'alert');
  const references = Number(object(chart.sharedData).references);
  const sharedScope = element('input');
  if (references > 1) {
    const scopes = element('fieldset', 'office-slide-chart-scopes');
    scopes.append(element('legend', '', label(['修改范围', 'Apply changes to'])));
    const current = element('input');
    for (const [input, value, caption] of [
      [current, 'selection', label(['只改当前图表', 'Only this chart'])],
      [sharedScope, 'shared', label([`更新共享源（${references} 处引用）`, `Shared source (${references} references)`])],
    ] as const) {
      input.type = 'radio';
      input.name = 'chart-data-scope';
      input.value = value;
      input.checked = value === 'selection';
      const option = element('label');
      option.append(input, caption);
      scopes.append(option);
    }
    form.append(scopes);
  }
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
  function collect() {
    error.textContent = '';
    const values: {
      index: number; name: string; categories?: string[]; xValues?: (number | '')[];
      values?: (number | '')[]; bubbleSizes?: (number | '')[];
    }[] = [];
    for (const item of series) {
      const categories = data(item.category);
      const numbers = data(item.value);
      const sizes = item.sizes && data(item.sizes);
      const newSizes = sizes && JSON.stringify(sizes) !== JSON.stringify(item.sizes?.original);
      const newValues = JSON.stringify(numbers) !== JSON.stringify(item.value.original);
      const newCategories = JSON.stringify(categories) !== JSON.stringify(item.category.original);
      const blanks = chart.chartType !== 'stock' && chart.chartType !== 'surface';
      const invalid = (value: string) => value.trim() ? !Number.isFinite(Number(value)) : !blanks;
      const number = (value: string) => value.trim() ? Number(value) : '';
      if (newValues && numbers.some(invalid) || newCategories && xy && categories.some(invalid)
          || newSizes && sizes.some(value => invalid(value) || Number(value) < 0)) {
        error.textContent = label([`请为${item.label}输入有效数值`, `Enter a valid number in every value cell for ${item.label}`]);
        return;
      }
      if (!workbook && (newCategories || newValues || newSizes) && (categories.length && categories.length !== numbers.length || sizes && sizes.length !== numbers.length)) {
        error.textContent = label([`${item.label}的类目和数值数量必须一致`, `The category and value counts for ${item.label} must match`]);
        return;
      }
      values.push({ index: item.index, name: item.name.value,
        ...(newCategories ? xy ? { xValues: categories.map(number) } : { categories } : {}),
        ...(newValues ? { values: numbers.map(number) } : {}), ...(newSizes ? { bubbleSizes: sizes.map(number) } : {}) });
    }
    const changedTitle = title && title.value !== stringValue(chart.title) ? { title: title.value } : {};
    return { ...changedTitle, series: values };
  }
  function queuePreview() {
    if (previewFrame) return;
    previewFrame = requestAnimationFrame(() => {
      previewFrame = 0;
      const changes = collect();
      if (!changes) return;
      const draft = originalSeries.map((item, index) => ({ ...item, ...changes.series[index] }));
      const plots = records(chart.plots);
      if (plots.length) plots[0] = { ...plots[0], series: draft };
      preview.replaceChildren(renderOfficeChart({ ...chart, ...changes, series: draft, plots }, options.theme));
    });
  }
  form.addEventListener('input', queuePreview);
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (apply.disabled) return;
    const changes = collect();
    if (!changes) return;
    apply.disabled = true;
    cancel.disabled = true;
    panel.setAttribute('aria-busy', 'true');
    tools.app.act(async () => {
      try {
        await applyChanges(references > 1 ? { ...changes, dataScope: sharedScope.checked ? 'shared' : 'selection' } : changes);
        if (panel.isConnected) tools.app.popups.close(true);
      } catch (failure) {
        if (panel.isConnected) error.textContent = failure instanceof Error ? failure.message : String(failure);
        else throw failure;
      } finally {
        apply.disabled = false;
        cancel.disabled = false;
        panel.removeAttribute('aria-busy');
      }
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
    // Never silently apply the top-left fragment of a disjoint selection.
    if (workbook && lines.some((line, dr) => line.split('\t').some((_, dc) => {
      const target = columns[column + dc]?.cells[row + dr];
      return !target || target.disabled;
    }))) {
      error.textContent = label(['粘贴区域超出图表数据范围，未修改任何单元格', 'Paste exceeds the chart data range. No cells changed.']);
      return;
    }
    if (!workbook) while (body.rows.length < row + lines.length) appendRow(body.rows.length);
    for (const [dr, line] of lines.entries()) for (const [dc, value] of line.split('\t').entries()) {
      const target = columns[column + dc]?.cells[row + dr];
      if (target && !target.disabled) target.value = value;
    }
    removeRow.disabled = body.rows.length <= 1;
    queuePreview();
  });
  return show();
}

// A combination chart may mix independent literal values with workbook series.
// Keep the latter visible for context, without exposing their caches as inputs.
function literalChartValues(tools:OfficeTools<SlideCommand>,panel:HTMLElement,chart:Fields,theme:Fields,preview:HTMLElement,
  save:(changes:Fields)=>Promise<void>) {
  const plots = records(chart.plots);
  const label = (text:Caption)=>tools.label(text);
  const choice = element('select');
  const title = label(['绘图区','Plot']);
  choice.setAttribute('aria-label',title);
  for (const [i,plot] of plots.entries()) {
    const names = records(plot.series).map(series=>stringValue(series.name)).filter(Boolean);
    choice.add(new Option((i+1)+' · '+(names.join(', ')||stringValue(plot.type)),String(i)));
  }
  choice.selectedIndex = plots.findIndex(p=>p.editableValues);
  const form = element('form');
  const source = element('p','office-slide-chart-data-source');
  source.setAttribute('aria-live','polite');
  const viewport = element('div','office-slide-chart-data-viewport');
  const error = element('div','office-slide-chart-data-error');
  error.setAttribute('role','alert');
  const footer = element('div','office-slide-chart-data-actions');
  const cancel = button(label(['取消','Cancel']),()=>tools.app.popups.close(true),undefined,'flat-button');
  const apply = element('button','primary-button');
  apply.type = 'submit';
  apply.textContent = label(['应用','Apply']);
  footer.append(cancel,apply);
  form.append(viewport,error,footer);
  panel.append(field(title,choice),source,form);
  function display() {
    const plotIndex = choice.selectedIndex;
    const plot = itemAt(plots, plotIndex);
    const editable = plot.editableValues===true;
    const series = records(plot.series);
    source.textContent = editable ? label(['图表内的数值，不会修改嵌入工作簿','Values stored in the chart. The workbook stays unchanged.'])
      : stringValue(object(chart.sourceWorkbook).partPath) || label(['当前绘图区只读','This plot is read-only']);
    const table = element('table','office-slide-chart-data-grid');
    const header = table.createTHead().insertRow();
    const body = table.createTBody();
    header.append(element('th','',label(['类目','Category'])));
    for(const item of series) header.append(element('th','',stringValue(item.name)));
    const values = series.map(item=>[...(slideValues(item.values) ?? [])]);
    const categories = series.map(item=>slideValues(item.categories) ?? []);
    const count = Math.max(0,...values.map(items=>items.length));
    for(let row=0;row<count;row++) {
      const tr = body.insertRow();
      const category = [...new Set(categories.map(items=>stringValue(items[row])).filter(Boolean))].join(' / ') || String(row+1);
      tr.append(element('th','',category));
      for(const [column,item] of series.entries()) {
        const before = itemAt(values, column)[row];
        const cell = input(stringValue(item.name)+' · '+category,stringValue(before));
        cell.dataset.chartRow = String(row);
        cell.dataset.chartColumn = String(column);
        cell.inputMode = 'decimal';
        cell.readOnly = !editable || !Number.isFinite(before);
        cell.required = !cell.readOnly;
        cell.oninput = () => {
          if (cell.readOnly) return;
          itemAt(values, column)[row] = cell.value.trim()?Number(cell.value):NaN;
          const valid = values.every(group=>group.every(v=>v==='' || Number.isFinite(v)));
          const draft = series.map((s,i)=>({...s,values:values[i]}));
          choice.disabled = series.some((s,i)=>JSON.stringify(s.values)!==JSON.stringify(values[i]));
          error.textContent = valid?'':label(['请在已有数据点输入有效数值','Enter a valid number for each existing point']);
          apply.disabled = !valid || !choice.disabled;
          if (!valid) return;
          const next = plots.map((p,i)=>i===plotIndex?{...p,series:draft}:p);
          preview.replaceChildren(renderOfficeChart({...chart,plots:next,...(plotIndex===0?{series:draft}:{})},theme));
        };
        tr.insertCell().append(cell);
      }
    }
    viewport.replaceChildren(table);
    error.textContent = '';
    apply.disabled = true;
    form.onsubmit = event => {
      event.preventDefault();
      if (apply.disabled || !editable) return;
      apply.disabled = cancel.disabled = true;
      const changes = series.map((item,i)=>({index:item.index,values:values[i]}));
      tools.app.act(async()=>{
        try {
          await save({plotIndex,series:changes});
          if (panel.isConnected) tools.app.popups.close(true);
        } catch(failure) {
          if (!panel.isConnected) throw failure;
          error.textContent = failure instanceof Error?failure.message:String(failure);
        } finally {
          apply.disabled = cancel.disabled = false;
        }
      });
    };
  }
  choice.onchange = display;
  display();
}
