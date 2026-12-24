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
import { isList } from '@mokrew/contracts/field-values';
import type { SheetSelection } from './sheet-workbench.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openSheetPivotDetails(app: Workbench, anchor: HTMLElement, selection: SheetSelection,
  read: (query: Fields, signal: AbortSignal) => Promise<Fields>, locate: (sheet: string, cell: string) => void): void {
  const local = (zh: string, en: string) => app.language.startsWith('zh') ? zh : en;
  const title = local('透视表详情', 'PivotTable details');
  const panel = element('section', 'menu form-popover sheet-pivot-details');
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', title);
  const header = element('header', 'sheet-pivot-details-header');
  header.append(element('strong', '', title), button(app.tr('close'), () => app.popups.close(true), 'x'));
  const body = element('div', 'sheet-pivot-details-body');
  body.setAttribute('aria-live', 'polite');
  const controller = new AbortController();
  panel.append(header, body);
  app.popups.open(anchor.getBoundingClientRect(), panel, true, false, 'bottom', () => controller.abort());

  function block(label: string, css: string): HTMLElement {
    const node = element('section', 'sheet-pivot-info ' + css);
    node.append(element('strong', '', label));
    body.append(node);
    return node;
  }
  function property(parent: HTMLElement, label: string, value: string | number | undefined) {
    if (value === '' || value === undefined) return;
    const line = element('div', 'sheet-pivot-property');
    line.append(element('span', 'muted', label), element('span', '', String(value)));
    parent.append(line);
  }
  function paint(value: Fields) {
    body.replaceChildren();
    const name = stringValue(value.name);
    if (!name) { body.append(element('p', 'muted', local('所选单元格不在透视表中', 'The selected cell is outside a PivotTable'))); return }
    const layout = object(value.layout);
    const modes: Record<string, string> = {
      compact: local('紧凑', 'Compact'), outline: local('大纲', 'Outline'), tabular: local('表格', 'Tabular'),
    };
    const overview = block(name, 'sheet-pivot-summary');
    property(overview, local('布局', 'Layout'), modes[stringValue(layout.mode)] ?? stringValue(layout.mode));
    property(overview, local('区域', 'Range'), stringValue(value.range));
    const listNames = (items: unknown) => records(items).map(item => stringValue(item.name)).filter(Boolean).join(' · ');
    property(overview, local('行字段', 'Row fields'), listNames(value.rows));
    property(overview, local('列字段', 'Column fields'), listNames(value.columns));
    for (const filter of records(value.filters)) property(overview, local('筛选', 'Filter'),
      [filter.source, filter.item].filter(item => item !== undefined).join(' · '));

    const measures = records(value.measures);
    const fields = records(value.calculatedFields), calculatedItems = records(value.calculatedItems);
    if (measures.length || fields.length || calculatedItems.length) {
      const calc = block(local('汇总与计算', 'Summary and calculation'), 'sheet-pivot-computations');
      const functions: Record<string, string> = {
        sum: local('求和', 'Sum'), average: local('平均值', 'Average'), count: local('计数', 'Count'),
        max: local('最大值', 'Maximum'), min: local('最小值', 'Minimum'),
      };
      const displayAs: Record<string, string> = {
        difference: local('差值', 'Difference from'), percent: local('百分比', 'Percent of'),
        percentDiff: local('百分比差值', 'Percent difference from'), runTotal: local('累计', 'Running total'),
        percentOfRow: local('占行汇总百分比', 'Percent of row total'), percentOfCol: local('占列汇总百分比', 'Percent of column total'),
        percentOfTotal: local('占总计百分比', 'Percent of grand total'), index: local('指数', 'Index'),
      };
      for (const measure of measures) {
        const mode = stringValue(measure.subtotal);
        const display = stringValue(measure.showDataAs);
        const extra = display && display !== 'normal' ? ' · ' + (displayAs[display] || display) : '';
        property(calc, stringValue(measure.name), (functions[mode] || mode) + extra);
      }
      for (const field of fields) property(calc, stringValue(field.name), stringValue(field.formula));
      for (const item of calculatedItems) property(calc, local('计算项', 'Calculated item') + (item.name ? ' · ' + item.name : ''),
        stringValue(item.formula));
    }
    const groups = records(value.groups);
    if (groups.length) {
      const grouping = block(local('分组字段', 'Grouped fields'), 'sheet-pivot-groups');
      const labels: Record<string, string> = {
        range: local('数值区间', 'Numeric range'), months: local('按月', 'Months'), quarters: local('按季度', 'Quarters'),
        days: local('按天', 'Days'), years: local('按年', 'Years'),
      };
      for (const group of groups) {
        const range = object(group.range);
        const kind = stringValue(range.kind);
        const bounds = [range.startDate ?? range.start, range.endDate ?? range.end].filter(item => item !== undefined).join(' – ');
        const items = isList(group.items) ? group.items.slice(0, 16).join(', ') : '';
        property(grouping, stringValue(group.name), [group.baseName, labels[kind] ?? kind,
          bounds, range.interval === undefined ? undefined : '×' + String(range.interval), items].filter(Boolean).join(' · '));
      }
    }
    const cache = object(value.cache);
    const dependents = records(value.dependencies);
    if (cache.id !== undefined || dependents.length) {
      const shared = block(local('缓存与关联透视表', 'Cache and connected PivotTables'), 'sheet-pivot-cache');
      property(shared, local('缓存编号', 'Cache ID'), numeric(cache.id));
      property(shared, local('数据记录', 'Source records'), typeof cache.records === 'number' ? cache.records : undefined);
      const source = object(cache.source);
      property(shared, local('数据源', 'Source'), [source.sheetName, source.reference].filter(Boolean).join('!'));
      for (const other of dependents) {
        const label = [other.name, [other.sheetName, other.reference].filter(Boolean).join('!')].filter(Boolean).join(' · ');
        const location = stringValue(other.sheet), cell = stringValue(other.cell);
        if (!location || !cell) { shared.append(element('div', 'muted', label)); continue }
        const jump = button(label, () => { app.popups.close(); locate(location, cell) }, undefined, 'sheet-pivot-related');
        jump.dataset.pivotName = stringValue(other.name);
        shared.append(jump);
      }
    }
    const charts = records(value.charts), slicers = records(value.slicers), timelines = records(value.timelines);
    if (charts.length) {
      const section = block(local('透视图', 'PivotCharts'), 'sheet-pivot-charts');
      for (const chart of charts) {
        property(section, stringValue(chart.sheetName) || local('图表', 'Chart'), stringValue(chart.source));
        if (typeof chart.formatId === 'number') property(section, local('图表格式编号', 'Chart format ID'), chart.formatId);
      }
    }
    const locations = (value: unknown) => records(value).map(item => [item.sheetName, item.name].filter(Boolean).join(' · ')).join(' / ');
    const caption = (value: unknown, fallback: unknown) => stringValue(records(value)[0]?.caption) || stringValue(fallback);
    const linkedReports = local('关联透视表', 'Connected PivotTables');
    const viewSheets = local('所在工作表', 'Worksheet views');
    if (slicers.length) {
      const section = block(local('切片器', 'Slicers'), 'sheet-pivot-slicers');
      for (const slicer of slicers) {
        property(section, caption(slicer.views, slicer.name), stringValue(slicer.field));
        property(section, viewSheets, locations(slicer.views));
        property(section, linkedReports, locations(slicer.references));
        const list = records(slicer.items);
        if (list.length) {
          const labels = (selected: boolean) => list.filter(item => Boolean(item.selected) === selected).slice(0, 20)
            .map(item => item.value === null ? local('空白', 'Blank') : String(item.value ?? item.index)).join(' · ');
          property(section, local('已选', 'Selected'), labels(true));
          property(section, local('未选', 'Unselected'), labels(false));
        }
      }
    }
    if (timelines.length) {
      const section = block(local('时间线', 'Timelines'), 'sheet-pivot-timelines');
      const date = (value: unknown) => stringValue(value).replace(/T00:00:00(?:Z)?$/u, '');
      const dateRange = (value: unknown) => Object.values(object(value)).map(date).filter(Boolean).join(' – ');
      for (const timeline of timelines) {
        property(section, caption(timeline.views, timeline.name), stringValue(timeline.field));
        property(section, viewSheets, locations(timeline.views));
        property(section, linkedReports, locations(timeline.references));
        property(section, local('选中日期', 'Selected dates'), dateRange(timeline.selection));
        property(section, local('可用日期', 'Available dates'), dateRange(timeline.bounds));
        for (const view of records(timeline.views)) {
          const levels = [local('年', 'Years'), local('季度', 'Quarters'), local('月', 'Months'), local('日', 'Days')];
          const level = typeof view.level === 'number' ? levels[view.level] : undefined;
          property(section, local('显示粒度', 'Display level'), [level, date(view.scrollPosition)].filter(Boolean).join(' · '));
        }
      }
    }
  }
  body.append(element('p', 'muted', local('正在读取透视表', 'Reading the PivotTable')));
  void read({ view: 'pivotDetails', sheet: selection.sheet, cell: selection.cell }, controller.signal).then(value => {
    if (!controller.signal.aborted) paint(object(value));
  }).catch(() => {
    if (!controller.signal.aborted) body.replaceChildren(element('p', 'muted', local('无法读取透视表详情', 'Unable to read the PivotTable')));
  });
}
