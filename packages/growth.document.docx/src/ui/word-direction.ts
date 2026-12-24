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
import { element } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { openWordSettings } from './word-settings.js';
import { docxVerticalParagraph } from '@mokrew/docx-shared/reflow';
import { paintWordEastAsianLayout } from './word/render/word-typography-layout.js';

type Area = 'page' | 'cell' | 'box';
const titles: Record<Area, Caption> = {
  page: ['当前节','Current section'],
  cell: ['所选单元格','Selected cells'],
  box: ['当前文本框','Current text box'],
};
export const pageDirections: readonly OfficeOption[] = [
  ['lrTb', ['横排','Horizontal']],
  ['tbRl', ['竖排','Vertical']],
  ['tbRlV', ['竖排（西文直立）','Vertical upright']],
  ['btLr', ['将所有文字旋转 270°','Rotate text 270°']],
  ['tbLrV', ['竖排（从左向右）','Vertical left to right']],
  ['lrTbV', ['中文字符逆时针旋转 90°','Rotate East Asian characters counterclockwise 90°']],
];
export const directionTitle:Caption = ['文字方向选项','Text direction options'];

export function wordDirectionDialog(tools:WordTools, owner:HTMLElement, area:Area, value:string,
  choices:readonly OfficeOption[], update:(direction:string)=>WordDocumentEditCommand, restore?:()=>void) {
  const current=choices.some(([key])=>key===value)?value:'';
  const options:readonly OfficeOption[]=current ? choices
    : [['',value?['保持现有方向','Keep current direction']:['混合','Mixed']],...choices];
  return openWordSettings(tools,owner,directionTitle,[{
    name:titles[area],requireChanges:true,fields:[{
      key:'direction',title:['文字方向','Text direction'],value:current,options,
    }],
  }],(values,dirty)=>dirty.has('direction')&&values.direction ? update(values.direction) : undefined,
  (sample,values)=>{
    const id=values.direction;
    sample.replaceChildren();
    sample.append(element('div','word-direction-scope',tools.label(titles[area])));
    if (!id) return;
    const text=element('div','word-direction-example');
    text.dataset.direction=id;
    const flow=docxVerticalParagraph(id==='eaVert'?'tbRlV':id);
    if (flow) {
      const sideways=area==='page' && (id==='tbRl'||id==='btLr');
      text.style.writingMode=sideways&&flow.reverse?'sideways-lr':flow.mode;
      text.style.textOrientation=sideways?'sideways':flow.orientation;
      if (!sideways&&flow.reverse) text.style.transform='rotate(180deg)';
    }
    for (const line of ['甲 A1','乙 B2']) {
      const span=element('span','',line);
      paintWordEastAsianLayout(span,{},!!flow,id==='lrTbV');
      if(text.firstChild)text.append(element('br'));
      text.append(span);
    }
    sample.append(text);
  },restore);
}

export function pageDirectionMenu(tools:WordTools, current:string, update:((direction:string)=>WordDocumentEditCommand)|undefined,
  hold?:(()=>undefined|(()=>void))) {
  const hints:Record<string,Caption>={
    tbRl:['所有文字顺时针旋转 90°','Rotate all text clockwise 90°'],
    btLr:['所有文字逆时针旋转 90°','Rotate all text counterclockwise 90°'],
    tbRlV:['垂直方向从右往左','Right to left'],
    tbLrV:['垂直方向从左往右','Left to right'],
  };
  const control:HTMLButtonElement=tools.menu(['文字方向','Text direction'],'text-cursor',update ? [
    ...pageDirections.map(([key,title])=>({...tools.item(title,update(key)),checked:current===key,
      ...(hints[key]?{shortcut:tools.label(hints[key])}:{})})),
    {label:tools.label(directionTitle),separated:true,run:()=>{
      wordDirectionDialog(tools,control,'page',current,pageDirections,update,hold?.());
    }},
  ]:[]);
  return wordMenuBranch(control,(section,activate)=>[
    {section,group:tools.label(['纸张和分栏','Orientation and columns']),label:tools.label(['文字方向','Text direction']),run:()=>activate(control)},
    {section,label:tools.label(directionTitle),disabled:!update,
      run:()=>{if(update)wordDirectionDialog(tools,control,'page',current,pageDirections,update,hold?.())}},
  ]);
}
