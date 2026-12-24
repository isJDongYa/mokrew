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
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { OfficeTools } from './office-ribbon.js';
import type { Caption } from '@mokrew/workbench/ui/values';

export type OfficeDisplay = 'navigation' | 'properties' | 'ruler' | 'guides' | 'grid' | 'marks' | 'fieldShading' | 'layers' | 'notes';
export type OfficeFile = { sourceSha256?: string; sourceAddress?: string; confirmSource?: () => Promise<void>; path: string; name: string; mime: string; base64: string };
export type OfficeView<Command extends object = Fields> = {
  tools: OfficeTools<Command>;
  pageTools: HTMLElement;
  show: (area: OfficeDisplay) => boolean;
  toggle: (area: OfficeDisplay) => void;
  search: (replace?: boolean) => void;
  navigate: (page: number) => void;
  file: (caption: Caption, anchor: HTMLElement, accept: readonly string[], run: (data: OfficeFile) => Promise<void>) => void;
  files: (caption: Caption, accept: readonly string[], run: (data: OfficeFile[]) => Promise<void>, anchor?: HTMLElement) => void;
};

export function blurOfficeInput(host: HTMLElement, extra?: string): void {
  const active = document.activeElement;
  if (active instanceof HTMLElement && host.contains(active) &&
      (active.matches('.document-inline-input, .office-properties :is(input, textarea, select)') || extra && active.matches(extra))) {
    active.blur();
  }
}

export const typefaces = ['Aptos', 'Arial', 'Calibri', 'Cambria', 'Georgia', 'Helvetica', 'Times New Roman',
  'Courier New', '苹方-简', '微软雅黑', '宋体', '黑体'].map(name => [name, [name, name]] as const);

export const fontSizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 28, 32, 36, 40, 48, 56, 64, 72]
  .map(size => [String(size), [String(size), String(size)]] as const);

export const alignments = [
  ['left', ['左对齐', 'Align left'], 'align-left'], ['center', ['居中', 'Center'], 'align-center'],
  ['right', ['右对齐', 'Align right'], 'align-right'], ['justify', ['两端对齐', 'Justify'], 'align-justify'],
] as const;

export function officeViewTools<Command extends object>(view: OfficeView<Command>, areas: readonly OfficeDisplay[]): HTMLElement[] {
  const labels = {
    navigation: [['导航窗格', 'Navigation pane'], 'panel-left'],
    properties: [['属性窗格', 'Properties pane'], 'panel-right'],
    ruler: [['标尺', 'Ruler'], 'ruler'],
    guides: [['参考线', 'Guides'], 'grid-2x2'],
    grid: [['网格', 'Grid'], 'grid-3x3'],
    marks: [['显示格式标记', 'Show formatting marks'], 'pilcrow'],
    fieldShading: [['显示域底纹', 'Show field shading'], 'braces'],
    layers: [['图层', 'Layers'], 'layers'],
    notes: [['显示讲者备注', 'Show speaker notes'], 'notebook-pen'],
  } as const;
  return areas.map(area => view.tools.action(labels[area][0], labels[area][1], () => view.toggle(area), { pressed: view.show(area) }));
}

export function navigationItem(name: string, label: string, activate: (event: MouseEvent) => void, thumbnail?: HTMLElement): HTMLButtonElement {
  const item = button(name, activate, undefined, 'office-nav-item');
  const index = element('span', 'office-nav-index', label);
  if (thumbnail) item.replaceChildren(index, thumbnail);
  else item.prepend(index);
  return item;
}

/** The source editor renders its own pages without inheriting the destination's selection. */
export type OfficePageSource = {
  app: Workbench;
  name: string;
  projection: Fields;
  signal: AbortSignal;
  resource(id: string): Promise<string>;
  read(fields: Fields): Promise<Fields>;
};
export type OfficePageImages = {
  files: { base64: string; width: number; height: number }[];
  details: string[];
};
