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
import { button, element } from '@mokrew/workbench/ui/elements';
import { itemAt, numeric, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeOption, OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { slideTableAppearance } from './slide-table-appearance.js';
import { alignments } from '@mokrew/document/ui/office-workbench';

export function tableAlignments(tools: OfficeTools<SlideCommand>, cells: Fields[], horizontal: (value: string) => SlideCommand | undefined,
  vertical: (value: string) => SlideCommand | undefined) {
  const paragraphs = cells.flatMap(cell => records(object(cell.textBody).paragraphs));
  const rows = alignments.slice(0, 3).map(([value, label, glyph]) =>
    tools.command(label, glyph, horizontal(value), { compact: true,
      pressed: paragraphs.length > 0 && paragraphs.every(item => (item.alignment ?? 'left') === value) }));
  const options = [
    ['top', ['顶端对齐', 'Align top'], 'align-vertical-justify-start'],
    ['middle', ['垂直居中', 'Align middle'], 'align-vertical-justify-center'],
    ['bottom', ['底端对齐', 'Align bottom'], 'align-vertical-justify-end'],
  ] as const;
  return tools.group(['对齐方式', 'Alignment'], tools.rows(rows, options.map(([value, label, glyph]) =>
    tools.command(label, glyph, vertical(value), { compact: true,
      pressed: cells.length > 0 && cells.every(cell => (cell.verticalAlignment ?? 'middle') === value) }))));
}

export function tableSelectionTools(tools: OfficeTools<SlideCommand>, shape: Fields, pivot: string | undefined,
  select: (first: string, last: string) => void) {
  const cells = records(shape.rows).flatMap(row => records(row.cells)).filter(item => !item.horizontalMerge && !item.verticalMerge);
  const active = cells.find(item => item.id === pivot);
  const choose = (matches: Fields[]) => {
    if (matches.length) select(stringValue(itemAt(matches, 0).id), stringValue(itemAt(matches, matches.length - 1).id));
  };
  const contains = (cell: Fields, key: 'row' | 'column') => numeric(active?.[key]) >= numeric(cell[key])
    && numeric(active?.[key]) < numeric(cell[key]) + Math.max(1, numeric(cell[key + 'Span']));
  return tools.menu(['选择', 'Select'], 'mouse-pointer-2', [
    { label: tools.label(['选择行', 'Select row']), disabled: !active, run: () => choose(cells.filter(item => contains(item, 'row'))) },
    { label: tools.label(['选择列', 'Select column']), disabled: !active, run: () => choose(cells.filter(item => contains(item, 'column'))) },
    { label: tools.label(['选择整表', 'Select table']), run: () => choose(cells) },
  ]);
}

export function tableStyleGallery(tools: OfficeTools<SlideCommand>, presentation: Fields, slide: Fields, table: Fields,
  options: readonly OfficeOption[], selected: string, choose: (id: string) => void) {
  const strip = element('div', 'office-slide-themes');
  const visible = options.slice(0, 3);
  const current = options.find(([id]) => id === selected);
  if (current && !visible.includes(current)) visible[visible.length - 1] = current;
  const preview = ([id, name]: OfficeOption, close?: () => void) => {
    const candidate = { ...table, styleId: id || table.styleId, inlineTableStyle: id ? undefined : table.inlineTableStyle,
      bounds: { width: 4000000, height: 2200000 }, tableFill: undefined,
      rows: Array.from({ length: 5 }, () => ({ height: 440000, cells: Array.from({ length: 4 }, () => ({})) })),
      columns: Array.from({ length: 4 }, () => ({ width: 1000000 })) };
    const appearance = slideTableAppearance(presentation, slide, candidate, {}, () => '1px', async () => '');
    const nameText = tools.label(name);
    const card = button(nameText, () => { close?.(); if (id && id !== selected) choose(id) }, undefined, 'office-mini-table');
    card.dataset.tableStyle = id;
    card.title = nameText;
    card.setAttribute('aria-pressed', String(selected === id));
    card.replaceChildren();
    appearance.paintFrame(card);
    for (let row = 0; row < 5; row++) for (let col = 0; col < 4; col++) {
      const cell = element('span');
      appearance.paintCell(cell, row, col);
      card.append(cell);
    }
    card.append(appearance.borders);
    return card;
  };
  for (const option of visible) strip.append(preview(option));
  const expand = tools.action(['更多表格样式','More table styles'], 'chevron-down', anchor => {
    const gallery = element('div', 'menu slide-table-style-list');
    gallery.setAttribute('role','group');
    gallery.setAttribute('aria-label',tools.label(['全部表格样式', 'All table styles']));
    for (const option of options) {
      const entry = element('div');
      entry.append(preview(option, () => close()),element('span','',tools.label(option[1])));
      gallery.append(entry);
    }
    const close = tools.app.popups.open(anchor.getBoundingClientRect(), gallery);
    gallery.querySelector<HTMLButtonElement>('[aria-pressed=true]')?.focus();
  }, { compact:true });
  strip.append(expand);
  return strip;
}

const tableEdges = [
  ['none', '无框线', 'No border'], ['all', '所有框线', 'All borders'], ['outside', '外侧框线', 'Outside borders'],
  ['inside', '内部框线', 'Inside borders'], ['top', '上框线', 'Top border'], ['bottom', '下框线', 'Bottom border'],
  ['left', '左框线', 'Left border'], ['right', '右框线', 'Right border'],
  ['insideH', '内部横框线', 'Inside horizontal borders'], ['insideV', '内部竖框线', 'Inside vertical borders'],
  ['diagonalDown', '斜下框线', 'Diagonal down border'], ['diagonalUp', '斜上框线', 'Diagonal up border'],
] as const;

export function tableBorderMenu(tools: OfficeTools<SlideCommand>, horizontal: boolean, vertical: boolean,
  make: (target: string) => SlideCommand | undefined) {
  const items = tableEdges.map(([target, zh, en]) => {
    const allowed = target === 'inside' ? horizontal || vertical
      : target === 'insideH' ? horizontal : target === 'insideV' ? vertical : true;
    return { ...tools.item([zh, en], allowed ? make(target) : undefined),
      separated: target === 'top' || target === 'insideH' || target === 'diagonalDown' };
  });
  return tools.menu(['应用到边框', 'Apply to borders'], 'square', items, false, 'position');
}

const weights = [.25, .5, .75, 1, 1.5, 2.25, 3, 4.5, 6];
const dashes = [['solid', '实线', 'Solid', ''], ['dash', '虚线', 'Dash', '7 3'],
  ['dot', '点线', 'Dot', '2 3'], ['dashDot', '点划线', 'Dash-dot', '7 3 2 3']] as const;
export function tablePenMenu(tools: OfficeTools<SlideCommand>, pen: { color: string; width: number; dash: string }, width: boolean,
  update: (pen: { color: string; width: number; dash: string }) => void) {
  const caption = width ? ['画笔粗细', 'Pen weight'] as const : ['画笔线型', 'Pen style'] as const;
  const action = tools.action(caption, width ? 'align-justify' : 'pen-line', anchor => {
    const content = element('div', 'menu slide-table-pen-list');
    content.setAttribute('role', 'menu');
    content.setAttribute('aria-label', tools.label(caption));
    const add = (label: string, checked: boolean, thickness: number, dash: string, apply: () => void) => {
      const control = button(label, () => { dismiss(); apply() });
      control.setAttribute('role', 'menuitemradio');
      control.setAttribute('aria-checked', String(checked));
      const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      svg.setAttribute('width', '100');
      svg.setAttribute('height', '16');
      const line = document.createElementNS('http://www.w3.org/2000/svg', 'line');
      line.setAttribute('stroke', 'currentColor');
      line.setAttribute('y1', '8');
      line.setAttribute('y2', '8');
      line.setAttribute('x2', '100');
      line.style.strokeWidth = thickness + 'pt';
      if (dash) line.setAttribute('stroke-dasharray', dash);
      svg.append(line);
      control.append(svg);
      content.append(control);
    };
    if (width) {
      for (const value of weights) add(value + tools.label([' 磅', ' pt']), value === pen.width, value, '',
        () => update({ ...pen, width: value }));
    } else {
      for (const [dash, zh, en, pattern] of dashes) add(tools.label([zh, en]), pen.dash === dash, 1, pattern,
        () => update({ ...pen, dash }));
    }
    const dismiss = tools.app.popups.open(anchor.getBoundingClientRect(), content);
    content.querySelector<HTMLButtonElement>('[aria-checked=true]')?.focus();
  });
  action.setAttribute('aria-haspopup', 'menu');
  return action;
}
