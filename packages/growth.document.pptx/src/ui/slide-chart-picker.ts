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
import { newPptxChartSpec, pptxSeriesColors } from '@mokrew/pptx-shared/pptx-chart-types';
import { renderOfficeChart } from '@mokrew/document/ui/office-chart';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

const kinds = [
  ['bar', ['柱状图', 'Column']], ['horizontal', ['条形图', 'Bar']], ['stacked', ['堆积柱形图', 'Stacked column']],
  ['line', ['折线图', 'Line']], ['pie', ['饼图', 'Pie']], ['scatter', ['散点图', 'Scatter']],
  ['area', ['面积图', 'Area']], ['doughnut', ['圆环图', 'Doughnut']], ['radar', ['雷达图', 'Radar']],
  ['bubble', ['气泡图', 'Bubble']], ['surface', ['曲面图', 'Surface']], ['stock', ['股价图', 'Stock']],
] as const satisfies readonly (readonly [string, Caption])[];

export function openSlideChartPicker(tools: OfficeTools<SlideCommand>, anchor: HTMLElement, insert: (command: SlideCommand) => void | Promise<void>, theme:Fields) {
  const label = (caption: Caption) => tools.label(caption);
  const panel = element('div', 'menu form-popover office-slide-chart-picker');
  panel.setAttribute('aria-label', label(['插入图表', 'Insert chart']));
  const form = element('form');
  const type = element('select');
  const typeLabel = label(['类型', 'Type']);
  type.setAttribute('aria-label', typeLabel);
  for (const [value, caption] of kinds) type.append(new Option(label(caption), value));
  const titleLabel = label(['标题', 'Title']);
  const title = input(titleLabel);
  const inputs = element('div');
  const error = element('div', 'form-popover-error');
  error.setAttribute('role', 'alert');
  const accept = element('button', 'primary-button', label(['插入', 'Insert']));
  accept.type = 'submit';
  const cancel = button(label(['取消', 'Cancel']), () => close(), undefined, 'flat-button');
  const actions = element('div', 'actions form-popover-actions');
  actions.append(cancel, accept);
  form.append(field(typeLabel, type), field(titleLabel, title), inputs, error, actions);
  const preview = element('div','office-slide-chart-create-preview');
  const sample = element('div');
  preview.append(element('strong','',label(['预览 · 当前幻灯片主题','Preview using slide theme'])),sample);
  panel.append(form,preview);
  const drafts = new Map<string, HTMLInputElement>();
  const parts = (field: HTMLInputElement) => field.value.split(/[,，]/u).map(value => value.trim());
  const numbers = (control: HTMLInputElement) => parts(control).map(value => value === '' ? null : Number(value));
  let command: () => SlideCommand;
  function render() {
    try {
      const seed = newPptxChartSpec(command(),false);
      const { chartType,title,options,axes,direction,xy } = seed;
      const series = seed.series.map((s,index)=>({ ...s,index,order:index,...(xy ? {xValues:s.categories} : {}) }));
      const simple = chartType==='bar' && direction!=='bar' || chartType==='line';
      const chartAppearance = simple ? {plot:chartType==='bar'?'column':'line',titlePresent:true,series:series.map(s=>({
        index:s.index,indices:s.values.flatMap((value,i)=>value===''?[]:[i]),points:[],
      }))} : undefined;
      const seriesPaints = chartType==='area' || options.radarStyle==='filled' ? Object.fromEntries(series.map(({index})=>[
        index,{color:'#'+pptxSeriesColors[index % pptxSeriesColors.length]}])) : undefined;
      sample.replaceChildren(renderOfficeChart({chartType,title,series,plotOptions:options,axes,direction,
        chartAppearance,seriesPaints,displayBlanksAs:'gap'},theme));
      error.hidden=true;
    } catch (failure) {
      sample.replaceChildren(element('p','',label(['请检查系列长度和数值','Check the series lengths and values'])));
      error.textContent=failure instanceof Error?failure.message:String(failure);
      error.hidden=false;
    }
  }
  function rebuild() {
    const choice = kinds.find(([value]) => value === type.value);
    if (!choice) throw new Error('Invalid chart type');
    const [kind] = choice;
    const chartType = kind === 'horizontal' || kind === 'stacked' ? 'bar' : kind;
    const xy = kind === 'bubble' || kind === 'scatter';
    const stock = kind === 'stock';
    const surface = kind === 'surface';
    inputs.replaceChildren();
    error.hidden = true;
    const control = (key: string, caption: Caption, initial = '') => {
      const address = kind + '.' + key;
      const entry = drafts.get(address) ?? input(label(caption), initial);
      drafts.set(address, entry);
      inputs.append(field(label(caption), entry));
      return entry;
    };
    const names = stock ? undefined : control('name', ['系列名称', 'Series name']);
    const categories = control('category', stock ? ['日期（逗号分隔）', 'Dates (comma-separated)'] :
      xy ? ['X 值（逗号分隔）', 'X values (comma-separated)'] : ['类目（逗号分隔）', 'Categories (comma-separated)'],
      stock ? '2026-01-05,2026-01-06,2026-01-07' : xy ? '1,2,3' : 'A,B,C');
    const values = stock ? undefined : control('value', xy ? ['Y 值（逗号分隔）', 'Y values (comma-separated)']
      : ['数值（逗号分隔）', 'Values (comma-separated)'], '1,2,3');
    const sizes = kind === 'bubble' ? control('sizes', ['气泡大小（逗号分隔）', 'Sizes (comma-separated)'], '3,5,2') : undefined;
    const extra = surface || kind === 'doughnut' || kind === 'stacked'
      ? control('extra', ['第二系列数值', 'Second series values'], '4,2,1') : undefined;
    const stockRows = stock ? [
      control('open', ['开盘价（可选）', 'Open (optional)'], '10,12,11'),
      control('high', ['最高价', 'High'], '14,14,15'), control('low', ['最低价', 'Low'], '9,10,10'),
      control('close', ['收盘价', 'Close'], '12,11,14'),
    ] : [];
    command = () => {
      const labels = parts(categories);
      const name = names?.value || title.value || label(['系列 1', 'Series 1']);
      const series = !values ? stockRows.filter((row,i) => i !== 0 || row.value.trim()).map(row =>
        ({ name: row.placeholder, categories: labels, values: numbers(row) }))
        : [{ name, ...(xy ? { xValues: numbers(categories) } : { categories: labels }), values: numbers(values),
          ...(sizes ? { bubbleSizes: numbers(sizes) } : {}) },
          ...(extra ? [{ name: label(['系列 2', 'Series 2']), categories: labels, values: numbers(extra) }] : [])];
      return { kind: 'presentation.addChart', chartType, title: title.value, series,
        ...(kind === 'horizontal' ? { direction: 'bar' } : {}), ...(kind === 'stacked' ? { grouping: 'stacked' } : {}) };
    };
    render();
  }
  form.addEventListener('input',event=>{ if (event.target!==type) render() });
  form.addEventListener('change',event=>{ if (event.target!==type) render() });
  type.addEventListener('change', rebuild);
  rebuild();
  form.addEventListener('submit', event => {
    event.preventDefault();
    if (accept.disabled) return;
    accept.disabled = cancel.disabled = true;
    error.hidden = true;
    tools.app.act(async () => {
      try {
        await insert(command());
        if (panel.isConnected) close();
      } catch (failure) {
        if (!panel.isConnected) throw failure;
        error.textContent = failure instanceof Error ? failure.message : String(failure);
        error.hidden = false;
      } finally { accept.disabled = cancel.disabled = false }
    });
  });
  const close = tools.app.popups.dialog(anchor.getBoundingClientRect(), panel, () => {
    if (anchor.isConnected && document.activeElement === document.body) anchor.focus({ preventScroll: true });
  });
}
