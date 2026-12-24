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
import { sheetColumn } from '@mokrew/document/sheet-layout';
import type { sheetAxes } from '@mokrew/document/sheet-layout';
import { button, element } from '@mokrew/workbench/ui/elements';

type OutlineAxis = 'row' | 'column';
type Axis = ReturnType<typeof sheetAxes>['rows'];
type Localize = (zh: string,en: string) => string;
export type SheetOutlineGroup = { axis: OutlineAxis; first: number; last: number; level: number; summary: number; collapsed: boolean };
export type SheetOutline = ReturnType<typeof mountSheetOutline>;
export const sheetOutlineLane = 16;

export function sheetOutlineDepth(groups: readonly SheetOutlineGroup[], axis: OutlineAxis): number {
  return groups.reduce((depth,group)=>group.axis===axis ? Math.max(depth,group.level+1) : depth,0);
}

export function mountSheetOutline(axis: OutlineAxis, groups: readonly SheetOutlineGroup[], label: Localize,
  numbers: boolean, change?: (level: number, group?: SheetOutlineGroup) => void) {
  const root = element('div','worksheet-outline');
  root.dataset.outlineAxis = axis;
  root.setAttribute('role','group');
  root.setAttribute('aria-label',axis==='row' ? label('行大纲','Row outline') : label('列大纲','Column outline'));
  const content = element('div','worksheet-outline-content');
  const levels = element('div','worksheet-outline-levels');
  const relevant = groups.filter(group=>group.axis===axis);
  const depth = sheetOutlineDepth(relevant,axis);
  if (numbers) for (let level=1;level<=depth;level++) {
    const name = (axis==='row' ? label('行大纲级别 ','Row outline level ') : label('列大纲级别 ','Column outline level '))+level;
    const control = button(name,()=>change?.(level),undefined,'worksheet-outline-control');
    control.textContent = String(level);
    control.title = name;
    control.dataset.outlineLevel = String(level);
    control.disabled = !change;
    control.setAttribute('aria-pressed',String(relevant.every(group=>group.collapsed===(group.level>=level))));
    levels.append(control);
  }
  root.append(content,levels);
  const across = axis==='column';
  const captions = new Map(relevant.map(group=>[group,across
    ? sheetColumn(group.first)+':'+sheetColumn(group.last) : group.first+':'+group.last]));
  const shared = new Map<string,number>();
  for (const range of captions.values()) shared.set(range,(shared.get(range) ?? 0)+1);

  function paint(geometry: { axis: Axis; heading: number; scroll: number; viewport: number; frozen: number }): void {
    const { axis,heading,scroll,viewport,frozen } = geometry;
    const fixed = axis.offset(frozen+1);
    const children: HTMLElement[] = [];
    for (const group of relevant) {
      const range = captions.get(group);
      if (!range) continue;
      const lane = (group.level-1)*sheetOutlineLane;
      const summarySize = axis.size(group.summary);
      const assignedScroll = group.summary<=frozen ? 0 : scroll;
      const summary = heading+axis.offset(group.summary)+summarySize/2-assignedScroll;
      if (!group.collapsed) {
        const logicalStart = Math.min(axis.offset(group.first),axis.offset(group.summary)+summarySize/2);
        const logicalEnd = Math.max(axis.offset(group.last+1),axis.offset(group.summary)+summarySize/2);
        const portions: [number,number][] = [
          [Math.max(heading+fixed,heading+Math.max(fixed,logicalStart)-scroll),Math.min(viewport,heading+logicalEnd-scroll)],
          [Math.max(heading,heading+logicalStart),Math.min(viewport,heading+fixed,heading+logicalEnd)],
        ];
        for (const [first,last] of portions) {
          if (last<=first) continue;
          const line = element('span','worksheet-outline-connection');
          line.dataset.outlineLevel = String(group.level);
          line.setAttribute('aria-hidden','true');
          const position = across ? {insetInlineStart:first+'px',top:lane+8+'px',inlineSize:last-first+'px'}
            : {top:first+'px',insetInlineStart:lane+8+'px',blockSize:last-first+'px'};
          Object.assign(line.style,position);
          children.push(line);
        }
      }
      const viewportStart = heading+(group.summary>frozen ? fixed : 0);
      if (!summarySize || summary<viewportStart || summary>viewport) continue;
      const matrix = across
        ? group.collapsed ? label('展开列组 ','Expand column group ') : label('折叠列组 ','Collapse column group ')
        : group.collapsed ? label('展开行组 ','Expand row group ') : label('折叠行组 ','Collapse row group ');
      const name = matrix+range+((shared.get(range) ?? 0)>1 ? label('，级别 ',' at level ')+group.level : '');
      const control = button(name,()=>change?.(group.level,group),undefined,'worksheet-outline-control worksheet-outline-toggle');
      control.textContent = group.collapsed ? '+' : '−';
      control.title = name;
      control.dataset.outlineLevel = String(group.level);
      control.disabled = !change;
      control.setAttribute('aria-expanded',String(!group.collapsed));
      if (across) { control.style.insetInlineStart = summary-7+'px'; control.style.top = lane+1+'px' }
      else { control.style.top = summary-7+'px'; control.style.insetInlineStart = lane+1+'px' }
      children.push(control);
    }
    content.replaceChildren(...children);
  }
  return {root,paint};
}
