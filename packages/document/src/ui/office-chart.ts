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
import { element } from '@mokrew/workbench/ui/elements';
import { object, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { paintOfficeChart } from '../drawing/office-chart.js';
import { chartSize } from '../drawing/slide-chart-scene.js';
import type { ChartScene } from '../drawing/slide-chart-scene.js';

export function renderOfficeChart(chart: Fields, theme: Fields = {}, scene?: ChartScene,
  canvas = element('canvas', 'office-chart')): HTMLCanvasElement {
  const { width, height } = chartSize;
  const appearance = object(chart.chartAppearance);
  if (chart.format === 'chartex') canvas.dataset.chartFormat = 'chartex';
  const ratio = appearance.plot ? 2 : 1;
  canvas.width = width * ratio;
  canvas.height = height * ratio;
  const title = stringValue(chart.title) || (appearance.titlePresent === false ? '' : stringValue(chart.name));
  canvas.setAttribute('role', 'img');
  canvas.setAttribute('aria-label', title || stringValue(chart.name) || 'Chart');
  const context = canvas.getContext('2d');
  if (!context) return canvas;
  context.scale(ratio,ratio);
  const { dataset, description } = paintOfficeChart(context, chart, theme, scene);
  Object.assign(canvas.dataset, dataset);
  if (description) canvas.setAttribute('aria-description', description);
  else canvas.removeAttribute('aria-description');
  return canvas;
}
