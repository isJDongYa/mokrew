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
import type { SingleEdit } from './sheet-workbench.js';
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Plan = {id:string;revision:number;skipped:number;values:{cell:string;value:number}[];commands:SingleEdit[]};

export function openSheetFormulaFreeze(app:Workbench,anchor:HTMLElement,ranges:readonly string[],
    preview:(signal:AbortSignal)=>Promise<Plan>,apply:(plan:Plan)=>Promise<boolean>) {
  const label=(caption:Caption)=>officeLabel(app,caption);
  const title=label(['转换公式为固定数值','Freeze numeric formulas']);
  const panel=element('div','menu form-popover sheet-formula-freeze');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const heading=element('strong','',title);
  const instruction=element('p','muted',label(['保留当前计算结果并替换相应公式。','Keep the calculated results and replace their formulas.']));
  const status=element('p','muted worksheet-formula-freeze-status',ranges.join(' · '));
  status.setAttribute('role','status');
  const values=element('div','sheet-data-preview');
  const footer=element('div','pdf-signing-actions');
  const commit=textButton(label(['确认替换公式','Replace formulas']),()=>app.act(write),'check');
  commit.disabled=true;
  footer.append(button(app.tr('close'),()=>app.popups.close(true),'x'),commit);
  panel.append(heading,instruction,status,values,footer);
  const controller=new AbortController();
  let plan:Plan|undefined;
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  void preview(controller.signal).then(result=>{
    if(controller.signal.aborted)return;
    plan=result;
    status.textContent=ranges.join(' · ')+' · '+label([
      result.values.length+' 个公式可转换 · '+result.skipped+' 个保留',
      result.values.length+' convertible formulas · '+result.skipped+' kept',
    ]);
    const table=element('table');
    const head=element('tr');
    head.append(element('th','',label(['单元格','Cell'])),element('th','',label(['当前计算结果','Calculated value'])));
    const body=element('tbody');
    for(const {cell,value} of result.values){
      const row=element('tr');
      row.dataset.frozenFormula=cell;
      row.append(element('td','',cell),element('td','',String(value)));
      body.append(row);
    }
    table.append(element('thead'),body);
    table.createTHead().append(head);
    values.replaceChildren(table);
    commit.disabled=!result.values.length;
  }).catch((error: unknown)=>{
    if(!controller.signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
  });

  async function write() {
    if(!plan||commit.disabled)return;
    commit.disabled=true;
    try{
      if(await apply(plan)&&!controller.signal.aborted)app.popups.close(true);
    }finally{commit.disabled=false}
  }
}
