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
import { pptxChartTypes, pptxChartType, pptxChartRestriction, pptxChartPreview } from '@mokrew/pptx-shared/pptx-chart-types';
import type { PptxChartType, ChartTypeRestriction } from '@mokrew/pptx-shared/pptx-chart-types';
import { button, element } from '@mokrew/workbench/ui/elements';
import { renderOfficeChart } from '@mokrew/document/ui/office-chart';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

const types: Record<PptxChartType, Caption> = {
  bar:['簇状柱形图','Clustered column'], horizontal:['簇状条形图','Clustered bar'], line:['折线图','Line'],
  radar:['雷达图','Radar'], stock:['盘高-盘低-收盘图','High-low-close'], area:['面积图','Area'],
  combo:['簇状柱形图与折线组合','Clustered column and line'], pie:['饼图','Pie'], scatter:['散点图','Scatter'], bubble:['气泡图','Bubble'],
};
const requirements: Record<ChartTypeRestriction, Caption> = {
  source:['当前图表结构不支持此转换','This chart structure cannot be converted'],
  hidden:['请先显示全部系列','Show all series first'],
  features:['请先移除不兼容的标签、标记或分析元素','Remove incompatible labels, markers or analysis elements first'],
  categories:['各系列须使用相同的分类与点数','Use equal-length series with shared categories'],
  radar:['至少需要三个分类','Requires at least three categories'],
  stock:['需要数值日期及最高、最低、收盘三个有序系列','Requires numeric dates and high, low and close in order'],
  combo:['至少需要两个系列','Requires at least two series'],
  pie:['仅接受一个非负系列，且总和必须大于零','Requires one nonnegative series with a positive total'],
  scatter:['分类须为数值型 X，系列须为数值型 Y','Requires numeric X categories and Y values'],
  bubble:['需要数值型 X 分类，以及 Y 和非负气泡大小两个系列','Requires numeric X categories, Y values and nonnegative sizes'],
};

export function chartTypeGallery(tools: OfficeTools<SlideCommand>, chart: Fields, theme: Fields, apply: (type:PptxChartType)=>Promise<void>) {
  const caption: Caption = ['更改图表类型','Change chart type'];
  const trigger = tools.action(caption,'chart-column-increasing',anchor => {
    const current = pptxChartType(chart);
    const panel = element('div','menu office-slide-chart-types');
    panel.setAttribute('role','dialog');
    panel.setAttribute('aria-label',tools.label(caption));
    const status = element('output');
    status.setAttribute('aria-live','polite');
    const choices = element('div','office-slide-chart-type-cards');
    const commit = async (type: PptxChartType) => {
      if (panel.hasAttribute('aria-busy')) return;
      panel.setAttribute('aria-busy','true');
      try {
        await apply(type);
        if (panel.isConnected) tools.app.popups.close();
      } catch (error) { status.textContent = error instanceof Error ? error.message : String(error) }
      finally { panel.removeAttribute('aria-busy') }
    };
    for (const type of pptxChartTypes) {
      const selected = type === current;
      const reason = !selected && pptxChartRestriction(chart,type);
      const caption = tools.label(types[type]);
      const control = button(caption,()=>tools.app.act(()=>commit(type)));
      control.dataset.chartFamily = type;
      control.setAttribute('aria-pressed', String(selected));
      control.disabled = selected || Boolean(reason);
      const text = element('span','',caption);
      if (reason) {
        const message = tools.label(requirements[reason]);
        control.setAttribute('aria-description',message);
        control.replaceChildren(text,element('small','',message));
      } else {
        const preview = renderOfficeChart(pptxChartPreview(chart,type),theme);
        preview.setAttribute('aria-hidden','true');
        control.replaceChildren(preview,text);
        if (selected) {
          control.setAttribute('aria-current','true');
          text.prepend('✓ ');
        }
      }
      choices.append(control);
    }
    const close = button(tools.label(['关闭','Close']),()=>tools.app.popups.close());
    panel.append(element('strong','',tools.label(['跟随当前幻灯片主题','Use the current slide theme'])),choices,status,close);
    tools.app.popups.open(anchor.getBoundingClientRect(),panel);
    (choices.querySelector<HTMLButtonElement>('button:enabled') ?? close).focus({preventScroll:true});
  });
  trigger.setAttribute('aria-haspopup','dialog');
  return trigger;
}
