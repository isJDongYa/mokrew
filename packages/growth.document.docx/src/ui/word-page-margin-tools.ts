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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import { wordMenuBranch } from './word-native-menu.js';
import { itemAt, numeric, object, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';

const sectionEdges: OfficeOption[] = [
  ['all', ['四边', 'All edges']], ['top', ['上边', 'Top']], ['left', ['左边', 'Left']],
  ['bottom', ['下边', 'Bottom']], ['right', ['右边', 'Right']],
];
const strokes: OfficeOption[] = [
  ['single', ['实线', 'Solid']], ['double', ['双线', 'Double']], ['thick', ['粗线', 'Thick']],
  ['dashed', ['虚线', 'Dashed']], ['dotted', ['点线', 'Dotted']], ['none', ['无', 'None']],
];
const restarts: OfficeOption[] = [
  ['newPage', ['每页重新开始', 'Restart each page']], ['newSection', ['每节重新开始', 'Restart each section']],
  ['continuous', ['连续', 'Continuous']],
];

export function wordPageBorderTools(tools: WordTools, sectionId: string, layout: Fields, writable: boolean): HTMLElement[] {
  const borders = object(layout.pageBorders);
  const edges = object(borders.edges);
  const first = object(edges.top ?? Object.values(edges)[0]);
  const stroke = stringValue(first.style);
  const color = stringValue(first.resolvedColor ?? first.color);
  return [
    tools.form(['页边框', 'Page borders'], 'square', [
      { id: 'edge', label: ['应用边', 'Apply to edge'], value: 'all', options: sectionEdges },
      { id: 'style', label: ['页边框线型', 'Border line style'], value: strokes.some(([id]) => id === stroke) ? stroke : 'single', options: strokes },
      { id: 'color', label: ['页边框颜色', 'Border color'], value: /^[\dA-F]{6}$/iu.test(color) ? '#' + color : '#394f60', type: 'color' },
      { id: 'width', label: ['页边框宽度（pt）', 'Border width (pt)'], value: stringValue(strokes.some(([id]) => id === stroke) ? first.size ?? 1 : 1), type: 'number' },
      { id: 'space', label: ['页边框间距（pt）', 'Border gap (pt)'], value: stringValue(first.space ?? 12), type: 'number' },
      { id: 'offset', label: ['页边框测量基准', 'Measure from'], value: stringValue(borders.offsetFrom ?? 'page'),
        options: [['page', ['页面边缘','Page edge']], ['text', ['正文边缘','Text edge']]] },
      { id: 'display', label: ['页边框显示范围', 'Border appears on'], value: stringValue(borders.display ?? 'allPages'),
        options: [['allPages', ['全部页','All pages']], ['firstPage', ['首页','First page']], ['notFirstPage', ['首页以外','All but first page']]] },
      { id: 'layer', label: ['页边框图层', 'Border layer'], value: stringValue(borders.zOrder ?? 'front'),
        options: [['front',['正文上方','In front of text']], ['back',['正文下方','Behind text']]] },
    ], writable ? data => ({
      kind: 'word.setSectionPageBorders', sectionId,
      borders: { display: data.display, offsetFrom: data.offset, zOrder: data.layer,
        edges: Object.fromEntries((data.edge === 'all' ? ['top','left','bottom','right'] : [data.edge ?? '']).map(edge => [edge,
          data.style === 'none' ? null : { style: data.style, size: Number(data.width), space: Number(data.space), color: data.color },
        ] as const)) },
    }) : undefined),
    tools.command(['清除页边框', 'Remove page borders'], 'eraser', writable && Object.keys(edges).length
      ? { kind: 'word.setSectionPageBorders', sectionId, borders: null } : undefined),
  ];
}

type LineNumberExceptions = { suppressSelected:boolean; blanksSuppressed:boolean; selected?:WordDocumentEditCommand; blanks?:WordDocumentEditCommand };
export function wordLineNumberTools(tools: WordTools, sectionId: string, layout: Fields, writable: boolean,
  exceptions:LineNumberExceptions): HTMLElement[] {
  const settings = object(layout.lineNumbering);
  const start = numeric(settings.start) + 1;
  const countBy = numeric(settings.countBy) || 1;
  const distance = typeof settings.distance === 'number' ? settings.distance : null;
  const command = (restart?: string) => ({ kind: 'word.setSectionLineNumbers' as const, sectionId,
    numbering: restart ? { start, countBy, distance, restart } : null });
  const active = numeric(settings.countBy) > 0 ? stringValue(settings.restart ?? 'newPage') : '';
  const options = tools.form(['行号设置', 'Line numbering settings'], 'list-ordered', [
      { id: 'start', label: ['起始行号', 'First line number'], value: String(start), type: 'number' },
      { id: 'countBy', label: ['行号显示间隔', 'Show every nth line'], value: String(countBy), type: 'number' },
      { id: 'distance', label: ['行号与正文间距（pt）', 'Distance from text (pt)'], value: distance === null ? '' : String(distance), type: 'number' },
      { id: 'restart', label: ['行号重启位置', 'Restart line numbers at'], value: stringValue(settings.restart ?? 'newPage'), options: restarts },
    ], writable ? data => ({
      kind: 'word.setSectionLineNumbers', sectionId,
      numbering: { start: Number(data.start), countBy: Number(data.countBy), distance: data.distance?.trim() ? Number(data.distance) : null,
        restart: data.restart },
    }) : undefined);
  const {suppressSelected,blanksSuppressed,selected,blanks}=exceptions;
  const settingsItem={label:tools.label(['行编号选项…','Line numbering options…']),run:()=>options.click()};
  const entries=[
      {...tools.item(['无行号', 'No line numbers'], command()),checked:!active},
      ...restarts.map(([restart, caption]) => ({...tools.item(caption, command(restart)),checked:active===restart})),
      {...tools.item(['禁止用于当前段落','Suppress for selected paragraphs'], selected),checkbox:true,checked:suppressSelected},
      {...tools.item(['空行不显示行号','Skip blank lines'], blanks),checkbox:true,checked:blanksSuppressed},
      settingsItem,
  ];
  const menu=tools.menu(['行号','Line numbers'],'list-ordered',writable?entries:[]);
  return [
    wordMenuBranch(menu,(_section,activate)=>[itemAt(entries, 0),itemAt(entries, 3),itemAt(entries, 1),itemAt(entries, 2),...entries.slice(4)].map((item,index)=>({
      ...item,run:item===settingsItem?()=>activate(options):item.run,
      section:tools.label(['视图','View']),group:tools.label(['行号','Line numbers']),separated:index===4||index===6,
    }))),
    options,
    tools.command(['当前段落取消行号','Suppress line numbers'], 'list-minus',selected,{pressed:suppressSelected}),
    tools.command(['空行取消行号','Skip blank lines'],'list-minus',blanks,{pressed:blanksSuppressed}),
  ];
}
