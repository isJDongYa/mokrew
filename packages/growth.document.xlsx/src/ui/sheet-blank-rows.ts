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
import { readBlankRows } from './sheet-action-results.js';
import type { SheetSelection } from './sheet-workbench.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { button, element, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';

export function sheetBlankRows(tools:OfficeTools,selected:()=>SheetSelection|undefined,
  read:(r:Fields)=>Promise<Fields>,batch:(commands:Fields[])=>Promise<void>):MenuAction {
  const t=(zh:string,en:string)=>tools.label([zh,en]);
  const label=t('删除空行','Delete blank rows');
  return {label,run:()=>tools.app.act(async()=>{
    const selection=selected();
    if(!selection||(selection.ranges?.length??1)>1)throw new Error(t('请选择一个连续区域','Select one contiguous range'));
    const {range,sheet}=selection;
    const request={view:'blank-rows',sheet,range};
    const {spans,expected}=readBlankRows(await read(request));
    const dialog=element('dialog','sheet-settings'),body=element('div','sheet-local-body'),
      status=element('div','muted'),footer=element('div','sheet-settings-actions');
    const close=()=>dialog.close();
    dialog.setAttribute('aria-label',label);
    dialog.onclose=()=>dialog.remove();
    const count=spans.reduce((n,s)=>n+s.count,0);
    const summary=count?t('将删除整行，合计 ','Entire rows to delete: ')+count:t('区域内未发现空行','No blank rows in this range');
    const info=element('div','muted',t('检查所选行的全部列。保留隐藏行、公式、批注和合并区域。','All columns checked. Hidden rows, formulas, notes and merged cells are retained.'));
    body.append(element('strong','',summary),info);
    if(count){
      const list=element('div','',spans.slice().reverse().map(({startRow,count})=>count===1?String(startRow):startRow+'–'+(startRow+count-1)).join(', '));
      list.style.overflowWrap='anywhere';
      body.append(list);
    }
    status.setAttribute('role','alert');
    const cancel=button(t('取消','Cancel'),close);
    const apply=button(label,async()=>{
      apply.disabled=cancel.disabled=true;
      try{
        const live=selected();
        if(live?.sheet!==sheet||live.range!==range||(live.ranges?.length??1)>1)
          throw new Error(t('选区已改变，请重新选择','Selection changed. Please try again.'));
        await read({...request,expected});
        if(!dialog.open)return;
        await batch(spans.map(({startRow,count})=>({kind:'sheet.deleteRows',sheetId:sheet,startRow,count})));
        close();
      }catch(error){status.textContent=error instanceof Error?error.message:String(error)}
      finally{cancel.disabled=false}
    },undefined,'primary-button');
    dialog.oncancel=event=>{if(cancel.disabled)event.preventDefault()};
    footer.append(cancel);
    if(count)footer.append(apply);
    dialog.append(element('h3','',label),body,status,footer);
    document.body.append(dialog);dialog.showModal();
  })};
}
