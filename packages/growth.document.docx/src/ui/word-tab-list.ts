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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element, icon, input, resourceIcon } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { wordFolderCaption } from './word-open-document.js';

export interface WordTabRow {
  name: string;
  location?: string;
  active: boolean;
  changed: boolean;
  pinned: boolean;
  select(): void;
  close(): void;
}

export function openWordTabList(app:Workbench, anchor:HTMLElement, rows:WordTabRow[], restore?:()=>void) {
  const en = app.language === 'en';
  const panel = element('div','menu word-tab-list');
  panel.setAttribute('aria-label',anchor.getAttribute('aria-label') ?? '');
  const search = input(en?'Filter by name or location':'按名称或位置筛选','','search');
  const list = element('div','word-tab-rows');
  const empty = element('p','menu-label',en?'No matching tabs':'没有匹配的标签页');
  empty.setAttribute('role','status');
  const picks = rows.map(row=>{
    const line = element('div','word-tab-row');
    const text = element('span','tab-copy');
    text.append(element('span','tab-name',row.name));
    if (row.location) text.append(element('span','tab-context',wordFolderCaption(row.location)));
    const label = row.name+(row.location?' · '+row.location:'');
    const pick = button(label,()=>{ dismiss();row.select() },undefined,'word-tab-pick');
    pick.replaceChildren(row.active?icon('check'):resourceIcon(row.name), text);
    pick.title=label;
    if (row.active) pick.setAttribute('aria-current','true');
    if (row.changed) {
      const changed = element('span','tab-dirty','●');
      changed.setAttribute('role','img');
      changed.setAttribute('aria-label',app.tr('unsavedChanges'));
      pick.append(changed);
      pick.setAttribute('aria-label',label+' · '+app.tr('unsavedChanges'));
    }
    const close = button((row.pinned?(en?'Pinned':'已固定'):app.tr('close'))+' · '+label,()=>{
      dismiss();
      row.close();
    },row.pinned?'pin':'x');
    close.disabled=row.pinned;
    line.append(pick,close);
    list.append(line);
    return {line,pick,searchable:label.toLocaleLowerCase()};
  });
  const visible = ()=>picks.filter(item=>!item.line.hidden);
  search.addEventListener('input',()=>{
    const needle=search.value.trim().toLocaleLowerCase();
    for(const item of picks)item.line.hidden=!item.searchable.includes(needle);
    empty.hidden=visible().length>0;
  });
  empty.hidden=true;
  panel.addEventListener('keydown',event=>{
    if(event.isComposing || event.keyCode===229)return;
    const shown=visible();
    if(event.target===search && event.key==='Enter'){
      event.preventDefault();
      if(!event.repeat)shown[0]?.pick.click();
    }else if(shown.length && (event.key==='ArrowDown'||event.key==='ArrowUp')){
      event.preventDefault();
      const index=shown.findIndex(item=>item.line.contains(document.activeElement));
      const next=event.key==='ArrowDown'?index+1:index<0?shown.length-1:index-1;
      itemAt(shown, (next+shown.length)%shown.length).pick.focus();
    }else return;
    event.stopPropagation();
  });
  panel.append(search,list,empty);
  anchor.setAttribute('aria-expanded','true');
  const dismiss=app.popups.dialog(anchor,panel,()=>{
    anchor.setAttribute('aria-expanded','false');
    restore?.();
  });
}
