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
import type { SlideCommand, SlidePatch } from './slide-command.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import { numeric, object, solidColor, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { type Caption } from '@mokrew/workbench/ui/values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { chartElementKey, type ChartElement, type ChartScene } from '@mokrew/document/drawing/slide-chart-scene';
import { chartElementCaption } from './slide-chart-controls.js';

// Keep the original EMUs / milliseconds until the user actually changes the displayed value.
export function slideNumber(tools: OfficeTools<SlideCommand>, caption: Caption, units: Caption, value: number | undefined,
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

export function slideCheck(tools: OfficeTools<SlideCommand>, caption: Caption, checked: boolean, apply?: (checked: boolean) => void) {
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

export function slideThemeGallery(tools: OfficeTools<SlideCommand>, themes: Fields[], current: string, count: number,
  preview: (command?: SlidePatch) => void) {
  const gallery = element('div', 'office-slide-themes');
  for (const [index, theme] of themes.entries()) {
    const path = stringValue(theme.partPath);
    const fonts = object(theme.fonts);
    const colors = object(theme.colors);
    const name = (stringValue(theme.name) || tools.label(['主题', 'Theme'])) + ' ' + (index + 1);
    const choice = button(name, () => {
      preview();
      if (path !== current) tools.app.act(() => tools.dispatch({ kind: 'presentation.setPresentationTheme', themePartPath: path }));
    }, undefined, 'office-slide-theme');
    choice.dataset.themePart = path;
    const sample = () => preview(current === path ? undefined : { themePartPath: path });
    choice.addEventListener('pointerenter', sample);
    choice.addEventListener('pointerleave', () => preview());
    choice.addEventListener('focus', () => { if (choice.matches(':focus-visible')) sample() });
    choice.addEventListener('blur', () => preview());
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

export function slideChartSelector(tools: OfficeTools<SlideCommand>, series: Fields[], scene: ChartScene, selection: ChartElement | undefined,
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
export function slidePaletteGallery(tools:OfficeTools<SlideCommand>,themes:Fields[],masterPartPath:string,base:Fields,
  preview:(command?:SlidePatch)=>void) {
  const title=tools.label(['配色方案','Color schemes']);
  const control=tools.action(['配色方案','Color schemes'],'swatch-book',anchor=>{
    const menu=element('div','menu pptx-color-schemes');
    menu.setAttribute('aria-label',title);
    menu.setAttribute('role','group');
    const reset=()=>preview();
    for(const [i,theme] of themes.entries()){
      const themePartPath=stringValue(theme.partPath);
      const colors=object(theme.colors);
      const name=stringValue(theme.colorSchemeName)||stringValue(theme.name)||title+' '+(i+1);
      const selected=themePartPath===base.partPath;
      const command={kind:'presentation.setPresentationTheme',masterPartPath,themePartPath,component:'colors'};
      const row=button(name,()=>{
        tools.app.popups.close();
        if(!selected)tools.app.act(()=>tools.dispatch(command));
      });
      row.dataset.palettePart=themePartPath;
      row.setAttribute('aria-pressed',String(selected));
      const band=element('span');
      for(const role of ['dk1','lt1','dk2','lt2','accent1','accent2','accent3','accent4','accent5','accent6']){
        const sample=element('i');
        sample.style.backgroundColor=solidColor(colors[role]);
        band.append(sample);
      }
      row.prepend(band);
      const show=()=>preview(selected?undefined:command);
      row.onpointerenter=show;row.onpointerleave=reset;
      row.onfocus=()=>{if(row.matches(':focus-visible'))show()};
      row.onblur=reset;
      menu.append(row);
    }
    tools.app.popups.open(anchor.getBoundingClientRect(),menu,true,false,'bottom',reset);
  },{disabled:!masterPartPath||!themes.length});
  control.setAttribute('aria-haspopup','true');
  return control;
}
