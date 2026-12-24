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
import type { SpreadsheetEdit, SheetSelection } from './sheet-workbench.js';
import { choice, reader, shape, text } from '@mokrew/contracts/response-checks';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { Fields } from '@mokrew/contracts/field-values';

type GroupInfo={kind:'shared'|'array';master:string;expression:string;range:string};
const readFormulaGroup=reader(shape<GroupInfo>({
  kind:choice('shared','array'),master:text,expression:text,range:text,
}), 'formula group');

export function openSheetFormulaGroup(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
  read:(request:Fields,signal:AbortSignal)=>Promise<unknown>,apply:(command:SpreadsheetEdit)=>Promise<void>):void {
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const title=local('编辑公式组','Edit formula group');
  const panel=element('div','menu form-popover sheet-formula-group');
  panel.setAttribute('aria-label',title);
  panel.setAttribute('role','dialog');
  const shell=element('div');
  const heading=element('strong','',title);
  const identity=element('p','muted');
  identity.setAttribute('role','status');
  const expression=element('textarea');
  expression.setAttribute('aria-label',local('源公式','Source formula'));
  expression.required=true;
  expression.rows=4;
  const range=input(local('原生结果区域','Native result range'),'','text');
  const actions=element('div','actions');
  const submit=element('button','primary-button',local('保存公式组','Save formula group'));
  submit.type='submit';
  submit.setAttribute('aria-label',local('保存公式组','Save formula group'));
  submit.disabled=true;
  const close=button(local('关闭','Close'),()=>app.popups.close(true),undefined,'flat-button');
  actions.append(submit,close);
  const form=element('form');
  form.append(field(local('源公式','Source formula'),expression),field(local('原生结果区域','Native result range'),range),actions);
  shell.append(heading,identity,form);
  panel.append(shell);
  const controller=new AbortController();
  let group:GroupInfo|undefined;
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  const show=()=>app.act(async()=>{
    try {
      const response=readFormulaGroup(await read({view:'formula-group',sheet:selection.sheet,cell:selection.cell},controller.signal));
      if(controller.signal.aborted)return;
      group=response;
      panel.dataset.formulaGroup=response.kind;
      const name=response.kind==='shared'?local('共享主公式','Shared formula master'):local('传统数组公式','Legacy array formula');
      identity.textContent=name+' · '+response.master;
      expression.value='='+response.expression;
      range.value=response.range;
      range.readOnly=response.kind==='shared';
      submit.disabled=false;
      expression.focus();
    } catch(error) {
      if(!controller.signal.aborted) identity.textContent=error instanceof Error?error.message:String(error);
    }
  });
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if(submit.disabled||!group)return;
    const selected=group;
    submit.disabled=true;
    app.act(async()=>{
      try {
        await apply({kind:'sheet.editFormulaGroup',sheetId:selection.sheet,master:selected.master,groupKind:selected.kind,
          expression:expression.value,range:range.value});
        if(panel.isConnected)app.popups.close(true);
      } catch(error) {
        identity.textContent=error instanceof Error?error.message:String(error);
        submit.disabled=false;
      }
    });
  });
  show();
}
