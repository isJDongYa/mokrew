import { sheetRange } from '@mokrew/document/sheet-layout';
import { chartElementOptions } from './slide-chart-element-options.js';
import { button, element } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Caption, Fields, OfficeTools } from './office-ribbon.js';
import { renderOfficeChart } from './office-chart.js';
import { chartElementCaption } from './slide-chart-controls.js';
import { mountSlideStyleGallery, slideStyleThumbnail } from './slide-style-gallery.js';
import type { ChartElement } from './slide-chart-scene.js';
import type { Workbench } from './web.js';

export const slideChartToolCaptions = {
  elements: ['图表元素', 'Chart elements'], styles: ['图表样式', 'Chart styles'], filters: ['图表筛选', 'Chart filters'],
} as const;
export type SlideChartTool = keyof typeof slideChartToolCaptions;
type Options = {
  theme: Fields;
  valid: () => boolean;
  commit: (kind: string, fields: Fields) => Promise<void>;
  closed: () => void;
};

export function openSlideChartTool(app: Workbench, anchor: HTMLElement, tool: SlideChartTool, chart: Fields,
  target: ChartElement | undefined, options: Options): () => void {
  const label = (caption: Caption) => officeLabel(app, caption);
  const appearance = object(chart.chartAppearance);
  const panel = element('div', 'menu form-popover office-slide-chart-tool');
  panel.dataset.chartTool = tool;
  panel.setAttribute('role', 'dialog');
  panel.setAttribute('aria-label', label(slideChartToolCaptions[tool]));
  const caption = target && tool === 'elements' ? chartElementCaption(app, target) : label(slideChartToolCaptions[tool]);
  panel.append(element('h3', '', caption));
  const status = element('output', 'office-slide-chart-tool-status');
  status.setAttribute('aria-live', 'polite');
  let dismiss: (() => void) | undefined;
  let pending = false;
  const apply = (kind: string, fields: Fields) => {
    if (pending || !options.valid()) return;
    pending = true;
    panel.setAttribute('aria-busy', 'true');
    status.textContent = '';
    app.act(async () => {
      try {
        await options.commit(kind, fields);
        dismiss?.();
      } catch (error) {
        if (panel.isConnected) status.textContent = error instanceof Error ? error.message : String(error);
      } finally {
        pending = false;
        panel.removeAttribute('aria-busy');
      }
    });
  };

  if (tool === 'styles') {
    const gallery = element('div', 'office-slide-chart-style-options');
    const presets: [number, Caption][] = [[10, ['实色', 'Solid']], [26, ['渐变', 'Gradient']]];
    const cards = presets.map(([style, name]) => {
      const card = button(label(name), () => apply('setChartStyle', { style }), undefined, 'office-slide-chart-style-option');
      card.dataset.chartStyle = String(style);
      card.setAttribute('aria-pressed', String(appearance.style === style));
      const preview = element('div', 'office-slide-chart-style-thumbnail');
      preview.setAttribute('aria-hidden', 'true');
      slideStyleThumbnail(preview, () => preview.append(renderOfficeChart({ ...chart, chartAppearance: { ...appearance, style } }, options.theme)));
      card.prepend(preview);
      return card;
    });
    mountSlideStyleGallery(app, panel, gallery, cards);
  } else if (tool === 'filters') {
    const choices = element('fieldset', 'office-slide-chart-filter-options');
    choices.append(element('legend', '', label(['显示的系列', 'Visible series'])));
    const filter = object(chart.seriesFilter);
    const prior = filter.hiddenSeries ?? appearance.hiddenSeries;
    const hidden = new Set(Array.isArray(prior) ? prior : []);
    const series = records(chart.series);
    const checks = series.map(item => {
      const name = stringValue(item.name) || label(['系列 ', 'Series ']) + (numeric(item.index) + 1);
      const box = element('input');
      box.type = 'checkbox';
      box.dataset.chartSeries = String(item.index);
      box.checked = !hidden.has(item.index);
      const row = element('label');
      row.append(box, element('span', '', name));
      choices.append(row);
      return box;
    });
    const preview = element('div', 'office-slide-chart-filter-preview');
    const filtered = () => checks.flatMap((box, index) => box.checked ? [] : [series[index]!.index]);
    const submit = button(label(['应用筛选', 'Apply filters']), () => apply('setChartSeriesFilter', { hiddenSeries: filtered() }),
      undefined, 'office-slide-chart-tool-apply');
    const update = () => {
      const hiddenSeries = filtered();
      const surface = chart.chartType === 'surface' || chart.chartType === 'surface-3d';
      const valid = series.length - hiddenSeries.length >= (surface ? 2 : 1);
      submit.disabled = !valid;
      status.textContent = valid ? '' : surface
        ? label(['曲面图至少显示两个数据系列', 'Keep at least two series visible for a surface chart'])
        : label(['至少显示一个数据系列', 'Keep at least one data series visible']);
      const candidate = filter.canFilterSeries ? { ...chart, seriesFilter: { ...filter, hiddenSeries } }
        : { ...chart, chartAppearance: { ...appearance, hiddenSeries } };
      preview.replaceChildren(...(valid ? [renderOfficeChart(candidate, options.theme)] : []));
    };
    choices.addEventListener('change', update);
    panel.append(choices, preview, submit);
    update();
  } else {
    const series = records(chart.series).find(item => item.index === target?.seriesIndex);
    const seriesAppearance = records(appearance.series).find(item => item.index === series?.index);
    const form = element('form', 'office-slide-chart-element-form');
    const submitAction = (run: () => void) => {
      const submit = button(label(['应用', 'Apply']), () => {}, undefined, 'office-slide-chart-tool-apply');
      submit.type = 'submit';
      form.append(submit);
      form.addEventListener('submit', event => { event.preventDefault(); run() });
    };
    const editText = (caption: Caption, value: string, run: (value: string) => void, writable = true) => {
      const field = element('label');
      const input = element('input');
      input.type = 'text';
      input.maxLength = 512;
      input.value = value;
      input.readOnly = !writable;
      field.append(element('span', '', label(caption)), input);
      form.append(field);
      if (writable) submitAction(() => run(input.value));
      else status.textContent = label(['文字来自所链接的数据或原生富文本', 'The text uses a linked source or native rich text']);
    };
    switch (target?.kind) {
      case 'title':
        editText(['图表标题文字', 'Chart title text'], stringValue(chart.title), text => apply('setChartTitle', { text }),
          appearance.titleEditable !== false);
        break;
      case 'axis':
      case 'axis-title': {
        const axis = target.axis!;
        const data = object(object(appearance.axisTitleTargets)[axis]);
        if (data.id) editText(['坐标轴标题文字', 'Axis title text'], stringValue(object(appearance.axisTitles)[axis]), text =>
          apply('setChartAxisTitle', { axis, axisId: data.id, text }), data.textEditable !== false);
        break;
      }
      case 'point':
      case 'label': {
        const point = records(seriesAppearance?.points).find(item => item.index === target.pointIndex);
        const indices = Array.isArray(seriesAppearance?.indices) ? seriesAppearance.indices : [];
        const index = indices.indexOf(target.pointIndex);
        const initial = stringValue(point?.text) || (Array.isArray(series?.categories) ? stringValue(series.categories[index]) : '');
        if (series && index >= 0) editText(['数据标签文字', 'Data label text'], initial, text =>
          apply('setChartPointLabel', { seriesIndex: series.index, pointIndex: target.pointIndex, text }), point?.textEditable !== false);
        break;
      }
      case 'legend': {
        const current = object(appearance.legend);
        const positions: [string | null, Caption][] = [
          ['b', ['底部', 'Bottom']], ['t', ['顶部', 'Top']], ['l', ['左侧', 'Left']], ['r', ['右侧', 'Right']],
          ['tr', ['右上', 'Top right']], [null, ['移除图例', 'Remove legend']],
        ];
        const choices = element('div', 'office-slide-chart-legend-positions');
        for (const [position, name] of positions) {
          const control = button(label(name), () => apply('setChartLegend', { position }));
          control.setAttribute('aria-pressed', String(current.position === position && !current.layout));
          choices.append(control);
        }
        form.append(choices);
        break;
      }
      default: {
        const defaults = { ...object(appearance.labels), ...object(seriesAppearance?.labels) };
        const labelFields: [string, Caption][] = [
          ['showValue', ['显示数值', 'Show values']], ['showSeries', ['显示系列名称', 'Show series names']],
          ['showCategory', ['显示类别名称', 'Show category names']],
        ];
        const checks = labelFields.map(([key, caption]) => {
          const check = element('input');
          check.type = 'checkbox';
          check.checked = !defaults.hidden && defaults[key] === true;
          const row = element('label');
          row.append(check, element('span', '', label(caption)));
          form.append(row);
          return [key, check] as const;
        });
        submitAction(() => apply('setChartDataLabels', {
          ...(target?.kind === 'series' && series ? { seriesIndex: series.index } : {}),
          position: stringValue(defaults.position) || (appearance.plot === 'column' ? 'outEnd' : 't'),
          separator: typeof defaults.separator === 'string' ? defaults.separator : ', ',
          ...Object.fromEntries(checks.map(([name, check]) => [name, check.checked])),
        }));
        if (!target || target.kind === 'area' || target.kind === 'plot') {
          const addLegend = button(label(appearance.legend ? ['移除图例', 'Remove legend'] : ['显示图例', 'Show legend']),
            () => apply('setChartLegend', { position: appearance.legend ? null : 'b' }));
          form.append(addLegend);
        }
      }
    }
    if (!form.childElementCount) status.textContent = label(['当前元素没有可编辑格式', 'This element has no editable settings']);
    panel.append(form,chartElementOptions(chart,target,label,apply));
  }
  panel.append(status);
  dismiss = app.popups.open(anchor, panel, true, false, 'bottom', options.closed);
  requestAnimationFrame(() => {
    if (panel.isConnected) panel.querySelector<HTMLElement>('input:not([readonly]), button:not(:disabled)')?.focus({ preventScroll: true });
  });
  return () => dismiss?.();
}

export function slideChartGallery(tools: OfficeTools, chart: Fields, theme: Fields, mode: 'layout' | 'style',
  apply: (field: string, options: Fields) => void) {
  const appearance = object(chart.chartAppearance);
  const layout = object(appearance.layout);
  const compact = layout.x === .20 && layout.y === .25 && layout.width === .65 && layout.height === .48;
  const strip = element('div', 'office-chart-ribbon-gallery');
  const card = (caption: Caption, preview: Fields, active: boolean, choose: () => void, disabled: boolean) => {
    const control = tools.action(caption, 'chart-column', choose, { pressed: active, disabled });
    control.dataset.chartGallery = mode;
    control.replaceChildren();
    slideStyleThumbnail(control, () => control.append(renderOfficeChart({ ...chart, chartAppearance: { ...appearance, ...preview } }, theme)));
    strip.append(control);
  };
  if (mode === 'style') {
    for (const [style, label] of [
      [10, ['实色', 'Solid']], [26, ['渐变', 'Gradient']], [11, ['单色', 'Monochrome']], [27, ['单色渐变', 'Monochrome gradient']],
    ] as const) card(label, { style }, appearance.style === style, () => apply('setChartStyle', { style }), appearance.canSetStyle !== true);
  } else {
    card(['自动布局', 'Automatic layout'], { layout: undefined }, !appearance.layout,
      () => apply('setChartLayout', { mode: 'automatic' }), !appearance.plot);
    card(['紧凑绘图区', 'Compact plot'], { layout: { target: 'inner', x: .20, y: .25, width: .65, height: .48 } }, compact,
      () => apply('setChartLayout', { mode: 'compact' }), !appearance.plot);
  }
  return strip;
}

export function slideChartSources(tools: OfficeTools, chart: Fields, selected: number | undefined, apply: (fields:Fields)=>Promise<void>) {
  const series = records(chart.series);
  const appearance = object(chart.chartAppearance);
  const rearrange = object(chart.sourceWorkbook).kind==='embedded' && !!chart.editableData && !!appearance.plot
    && !(Array.isArray(appearance.hiddenSeries) && appearance.hiddenSeries.length);
  const caption: Caption = ['选择数据', 'Select data'];
  const control = tools.action(caption, 'table-2', anchor => {
    const panel = element('div', 'menu office-chart-source-menu');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', tools.label(caption));
    const choose = element('select');
    choose.setAttribute('aria-label', tools.label(['数据系列', 'Data series']));
    for (const item of series) choose.append(new Option(stringValue(item.name) || String(numeric(item.index) + 1), stringValue(item.index)));
    const area = element('div');
    const value = (formula: unknown, values: unknown) => stringValue(formula)
      || (Array.isArray(values) ? values.map(stringValue).join(', ') : '') || '—';
    const actions=element('div');
    const feedback=element('output');
    feedback.setAttribute('aria-live','polite');
    const range=element('input');
    range.setAttribute('aria-label',tools.label(['数值区域','Values range']));
    const commit=async (fields:Fields)=>{
      if (panel.hasAttribute('aria-busy')) return;
      panel.setAttribute('aria-busy','true');
      try {
        await apply(fields);
        if (panel.isConnected) tools.app.popups.close();
      } catch (error) { feedback.textContent=error instanceof Error?error.message:String(error) }
      finally {panel.removeAttribute('aria-busy')}
    };
    const action=(caption:Caption,fields:()=>Fields)=>button(tools.label(caption),()=>tools.app.act(()=>commit(fields())));
    const source=action(['应用数值区域','Apply range'],()=>({seriesIndex:Number(choose.value),sourceRange:range.value}));
    const change=(caption:Caption,name:string)=>action(caption,()=>({action:name,seriesIndex:Number(choose.value)}));
    const up=change(['上移系列','Move series up'],'earlier');
    const down=change(['下移系列','Move series down'],'later');
    const remove=change(['删除系列','Remove series'],'remove');
    const transpose=change(['切换行列','Switch row/column'],'transpose');
    Object.assign(actions.style,{display:'grid',gridTemplateColumns:'1fr 1fr',gap:'4px'});
    actions.append(up,down,remove,transpose);
    const validate=()=>{
      const area=sheetRange(range.value);
      const categories=series[choose.selectedIndex]?.categories;
      const expected=Array.isArray(categories)?categories.length:0;
      const valid=area?.sheet && (area.start.row===area.end.row || area.start.column===area.end.column) &&
        area.end.row-area.start.row+area.end.column-area.start.column+1===expected;
      source.disabled=!valid;
      range.setAttribute('aria-invalid',String(!valid));
      feedback.textContent=valid?'':tools.label(['数值区域必须包含工作表名，并与分类数相同','Use a local range with the same number of categories']);
    };
    range.addEventListener('input',validate);
    const render = () => {
      const current = series[choose.selectedIndex];
      up.disabled=choose.selectedIndex===0;
      down.disabled=choose.selectedIndex===series.length-1;
      remove.disabled=series.length<2;
      transpose.disabled=!appearance.canAddSeries;
      range.value=stringValue(current?.valueFormula);
      validate();
      area.replaceChildren(element('strong', '', tools.label(['分类区域', 'Categories'])),
        element('p', '', value(current?.categoryFormula, current?.categories)),
        element('strong', '', tools.label(['数值区域', 'Values'])),
        element('p', '', value(current?.valueFormula, current?.values)));
    };
    if (selected !== undefined) choose.value = String(selected);
    choose.onchange = render;
    render();
    panel.append(choose, area);
    if (rearrange) panel.append(range,source,actions,feedback);
    panel.append(button(tools.label(['关闭', 'Close']), () => tools.app.popups.close()));
    tools.app.popups.open(anchor.getBoundingClientRect(), panel);
    choose.focus();
  }, { disabled: !series.length });
  control.setAttribute('aria-haspopup', 'dialog');
  return control;
}
