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
import { finite, flag, list, optional, reader, shape, text } from '@mokrew/contracts/response-checks';
import type { SheetSelection } from './sheet-workbench.js';
import {openWhatIfDialog,type WhatIfSession} from './sheet-what-if-dialog.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { Fields } from '@mokrew/contracts/field-values';

export type SheetWhatIfTool = 'whatIfScenario' | 'whatIfTable' | 'whatIfSeek';

const readScenarios=reader(shape({
  current:optional(finite),
  items:list(shape({
    name:text,comment:optional(text),hidden:optional(flag),
    inputs:list(shape({reference:text,value:text,deleted:optional(flag),undone:optional(flag)})),
  })),
}), 'worksheet scenarios');

export function openSheetWhatIf(app:Workbench,anchor:HTMLElement,tool:SheetWhatIfTool,selection:SheetSelection,
  read:(request:Fields,signal:AbortSignal)=>Promise<unknown>,
  apply:(command:Fields)=>Promise<void>,session:WhatIfSession):void {
  if(tool!=='whatIfScenario')return openWhatIfDialog(app,selection,tool==='whatIfSeek',session);
  const local=(zh:string,en:string)=>app.language.startsWith('zh') ? zh : en;
  const label=local('方案管理器','Scenario manager');
  const panel=element('div','menu form-popover sheet-what-if');
  panel.setAttribute('aria-label',label);
  panel.setAttribute('role','dialog');
  const shell=element('div','sheet-what-if-shell');
  panel.append(shell);
  shell.append(element('strong','',label));
  const form=element('div','sheet-what-if-fields');
  const content=element('div','sheet-what-if-results');
  const message=element('div','muted');
  message.setAttribute('role','status');
  shell.append(form,content,message);
  const controller=new AbortController();
  const raw=async (action:string,fields:Fields={}) => read({view:'what-if',sheetId:selection.sheet,action,...fields},controller.signal);
  const command=(kind:string, fields:Fields={})=>apply({kind,sheetId:selection.sheet,...fields});
  const change=(action:()=>Promise<void>)=>app.act(async()=>{
    if(panel.hasAttribute('aria-busy')) return;
    panel.setAttribute('aria-busy','true');
    message.textContent='';
    try {await action()}
    catch(error) {message.textContent=error instanceof Error ? error.message : String(error)}
    finally {panel.removeAttribute('aria-busy')}
  });
  const createInput=(zh:string,en:string,value='',type='text')=>{
    const name=local(zh,en);
    const control=input(name,value,type);
    if(type==='number')control.step='any';
    form.append(field(name,control));
    return control;
  };
  const actions=element('div','actions');
  const close=button(local('关闭','Close'),()=>app.popups.close(true),undefined,'flat-button');
  actions.append(close);
  shell.append(actions);

  const name=createInput('方案名称','Scenario name');
  const comment=createInput('备注','Comment');
  const values=element('textarea');
  const inputs=local('变量（单元格=数值或文本，每行一个）','Variables (cell=value, one per line)');
  values.setAttribute('aria-label',inputs);
  form.append(field(inputs,values));
  const save=button(local('保存方案','Save scenario'),()=>change(async()=>{
    const variables=values.value.split(/\r?\n/u).map(line=>line.trim()).filter(Boolean).map(line=>{
      const separator=line.indexOf('=');
      if(separator<=0) throw new Error(local('每个变量需要单元格和值','Each variable needs a cell and value'));
      return {reference:line.slice(0,separator).trim(),value:line.slice(separator+1)};
    });
    await command('sheet.saveWhatIfScenario',{name:name.value,comment:comment.value,inputs:variables});
    name.value='';
    await refreshScenarios();
  }),undefined,'primary-button');
  actions.prepend(save);
  async function refreshScenarios() {
    const response=readScenarios(await raw('scenarios'));

    if(controller.signal.aborted)return;
    content.replaceChildren(...response.items.flatMap((item,index)=>{
      if(item.hidden) return [];
      const row=element('div','sheet-what-if-scenario');
      row.dataset.scenario=item.name;
      row.toggleAttribute('data-active',response.current===index);
      const title=element('strong','',item.name);
      title.title=item.comment??'';
      const variables=item.inputs.filter(input=>!input.deleted&&!input.undone).map(input=>input.reference+' = '+input.value).join(' · ');
      row.append(title,element('span','',variables),button(local('应用方案','Apply scenario'),()=>change(async()=>{
        await command('sheet.applyWhatIfScenario',{name:item.name});
        await refreshScenarios();
      }),undefined,'flat-button'));
      return [row];
    }));
  }
  change(refreshScenarios);
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  form.querySelector<HTMLElement>('input:not([disabled])')?.focus();
}
