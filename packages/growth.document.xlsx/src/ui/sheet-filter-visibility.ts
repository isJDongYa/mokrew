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
import { button, element } from '@mokrew/workbench/ui/elements';
import {localPanel} from './sheet-local-panels.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Resolution={manual:number[];filtered:number[]};

// One persisted hidden flag cannot distinguish a manual hide from a failed
// condition. Ask only when the operation would discard an imported mask.
// Page the choices to avoid creating a DOM node for every row in a large file.
export function reviewHiddenRows(tools:OfficeTools,anchor:HTMLElement,indices:number[],commit:(answer:Resolution)=>Promise<void>) {
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const hidden=new Set(indices);
  const perPage=48;
  let offset=0;
  const dialog=localPanel(tools,anchor,t('确认隐藏行','Review hidden rows'),t('确定','OK'),async()=>{
    const manual=indices.filter(n=>hidden.has(n));
    const filtered=indices.filter(n=>!hidden.has(n));
    await commit({manual,filtered});
    dialog.close();
  });
  dialog.panel.classList.add('sheet-hidden-review');
  const caption=element('p','muted',t(
    '原文件没有区分手动隐藏和筛选隐藏。请勾选清除筛选后仍要隐藏的行。已知的手动隐藏行会保留。',
    'This file does not distinguish manual hides from filtering. Check rows to keep hidden. Known manual hides are preserved.'));
  const list=element('div','sheet-hidden-rows');
  const select=element('input');
  select.type='checkbox';
  select.setAttribute('aria-label',t('全部保留','Keep all hidden'));
  const toggle=element('label');
  toggle.append(select,document.createTextNode(t('全部保留','Keep all hidden')));
  const summary=element('span','muted');
  const back=button(t('上一页','Previous page'),()=>{offset-=perPage;render()},'chevron-left');
  const more=button(t('下一页','Next page'),()=>{offset+=perPage;render()},'chevron-right');
  const toolbar=element('div','sheet-hidden-actions');
  toolbar.append(toggle,summary);
  if(indices.length>perPage)toolbar.append(back,more);
  function update(){
    select.checked=hidden.size===indices.length;
    select.indeterminate=hidden.size>0&&!select.checked;
    summary.textContent=t('保留 '+hidden.size+' / '+indices.length+' 行','Keep '+hidden.size+' / '+indices.length+' hidden');
  }
  function render(){
    list.replaceChildren();
    for(const index of indices.slice(offset,offset+perPage)){
      const check=element('input');
      check.type='checkbox';
      check.dataset.hiddenRow=String(index);
      check.checked=hidden.has(index);
      check.onchange=()=>{if(check.checked)hidden.add(index);else hidden.delete(index);update()};
      const row=element('label');
      row.append(check,document.createTextNode(t('第 '+index+' 行','Row '+index)));
      list.append(row);
    }
    list.scrollTop=0;
    back.disabled=offset===0;
    more.disabled=offset+perPage>=indices.length;
    update();
  }
  select.onchange=()=>{
    hidden.clear();
    if(select.checked)for(const row of indices)hidden.add(row);
    render();
  };
  render();
  dialog.body.append(caption,toolbar,list);
  dialog.open();
}
