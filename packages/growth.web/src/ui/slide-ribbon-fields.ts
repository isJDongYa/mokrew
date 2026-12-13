import { button, element, input } from './dom.js';
import { numeric, object, solidColor, stringValue, type Caption, type Fields, type OfficeTools } from './office-ribbon.js';
import { chartElementKey, type ChartElement, type ChartScene } from './slide-chart-scene.js';
import { chartElementCaption } from './slide-chart-controls.js';

// Keep the original EMUs / milliseconds until the user actually changes the displayed value.
export function slideNumber(tools: OfficeTools, caption: Caption, units: Caption, value: number | undefined,
  change?: (value: number) => void, min = 0, step = .01, max?: number): HTMLLabelElement {
  const name = tools.label(caption);
  const wrap = element('label', 'office-slide-number');
  const initial = value == null ? '' : value.toFixed(2);
  const field = input(name + ' (' + tools.label(units) + ')', initial, 'number');
  field.placeholder = '—';
  field.min = String(min);
  if (max != null) field.max = String(max);
  field.step = String(step);
  field.disabled = !change;
  field.dataset.officeCommand = name;
  field.addEventListener('keydown', event => {
    if (event.key === 'Escape') {
      event.preventDefault();
      event.stopPropagation();
      field.value = initial;
      field.blur();
    } else if (event.key === 'Enter') {
      event.preventDefault();
      field.blur();
    }
  });
  field.addEventListener('change', () => {
    const next = field.valueAsNumber;
    if (!Number.isFinite(next) || !field.validity.valid || next === Number(initial)) field.value = initial;
    else change?.(next);
  });
  wrap.append(element('span', '', name), field, element('span', '', tools.label(units)));
  return wrap;
}

export function slideCheck(tools: OfficeTools, caption: Caption, checked: boolean, apply?: (checked: boolean) => void) {
  const name = tools.label(caption);
  const label = element('label', 'office-slide-check');
  const field = input(name, '', 'checkbox');
  field.checked = checked;
  field.disabled = !apply;
  field.dataset.officeCommand = name;
  field.addEventListener('change', () => apply?.(field.checked));
  label.append(field, name);
  return label;
}

export function slideThemeGallery(tools: OfficeTools, themes: Fields[], current: string, count: number) {
  const gallery = element('div', 'office-slide-themes');
  for (const [index, theme] of themes.entries()) {
    const path = stringValue(theme.partPath);
    const fonts = object(theme.fonts);
    const colors = object(theme.colors);
    const name = (stringValue(theme.name) || tools.label(['主题', 'Theme'])) + ' ' + (index + 1);
    const choice = button(name, () => {
      if (path !== current) tools.app.act(() => tools.dispatch({ kind: 'presentation.setPresentationTheme', themePartPath: path }));
    }, undefined, 'office-slide-theme');
    choice.dataset.themePart = path;
    choice.setAttribute('aria-pressed', String(current === path));
    choice.title = name + tools.label([' · 应用到全部 ' + count + ' 页', ' · Apply to all ' + count + ' slides']);
    choice.style.backgroundColor = solidColor(colors.lt1) || '#fff';
    choice.style.color = solidColor(colors.dk1) || '#222';
    const title = element('strong', '', tools.label(['标题 Aa', 'Title Aa']));
    title.style.fontFamily = stringValue(fonts.majorLatin);
    title.style.color = solidColor(colors.dk2);
    const body = element('span', '', tools.label(['正文', 'Body']));
    body.style.fontFamily = stringValue(fonts.minorLatin);
    const palette = element('div');
    for (let i = 1; i <= 6; i++) {
      const swatch = element('i');
      swatch.style.backgroundColor = solidColor(colors['accent' + i]);
      palette.append(swatch);
    }
    choice.replaceChildren(title, body, palette);
    gallery.append(choice);
  }
  return gallery;
}

export function slideChartSelector(tools: OfficeTools, series: Fields[], scene: ChartScene, selection: ChartElement | undefined,
  select: (target: ChartElement) => void) {
  const targets = new Map<string, ChartElement>();
  const add = (target: ChartElement) => targets.set(chartElementKey(target), target);
  const area: ChartElement = { kind: 'area' };
  add(area);
  for (const { target } of scene) {
    if (target.seriesIndex != null) add({ kind: 'series', seriesIndex: target.seriesIndex });
    add(target);
  }
  if (selection) add(selection);
  const field = tools.select(['当前图表元素', 'Current chart element'], chartElementKey(selection ?? area),
    [...targets].map(([key, target]) => {
      const row = series.find(item => item.index === target.seriesIndex);
      let label = chartElementCaption(tools.app, target);
      if (row) {
        const name = stringValue(row.name) || String(numeric(row.index) + 1);
        label = tools.label(['系列“' + name + '”', 'Series “' + name + '”']);
        if (target.pointIndex != null) label += tools.label([' 点 ', ' Point ']) + (target.pointIndex + 1);
        if (target.kind === 'label') label += tools.label([' 数据标签', ' Data label']);
      }
      return [key, [label, label]];
    }), key => { const next = targets.get(key); if (next) select(next) });
  field.classList.add('office-chart-current');
  field.title = field.selectedOptions[0]?.text ?? '';
  return field;
}
