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
import { readGoalPreview } from './sheet-action-results.js';
import { button, element, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { isList, type Fields } from '@mokrew/contracts/field-values';

export interface WhatIfSession {
  pick:(change:(value:string)=>void)=>(()=>void)|undefined;
  preview:(fields:Fields,signal:AbortSignal)=>Promise<{version:number;result:Fields}>;
  submit:(command:SpreadsheetEdit,version:number)=>Promise<void>;
}

const absolute=(range:string)=>range.toUpperCase().replace(/\$?([A-Z]+)\$?(\d+)/gu,'$$$1$$$2');
const numeric=(value:unknown)=>String(Number(Number(value).toPrecision(12)));
type Planned={command:SpreadsheetEdit;version:number};

export function openWhatIfDialog(app:Workbench,selection:SheetSelection,seek:boolean,session:WhatIfSession){
  const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const title=seek?t('单变量求解','Goal Seek'):t('模拟运算表','Data table');
  const ok=t('确定','OK'),cancel=t('取消','Cancel');
  const dialog=element('dialog','sheet-settings sheet-what-if sheet-what-entry');
  dialog.ariaLabel=title;dialog.setAttribute('role','dialog');
  const header=element('strong','',title);
  const fields=element('div','sheet-what-if-fields');
  const content=element('div','sheet-what-if-results');
  const message=element('div','sheet-what-message');
  message.setAttribute('role','status');
  const actions=element('div','sheet-settings-actions');
  const controller=new AbortController();
  const {signal}=controller;
  const sheetId=selection.sheet;
  let proposed:Planned|undefined,busy=false,active:HTMLInputElement|undefined;
  let compact:{field:HTMLInputElement;old:string}|undefined;
  let release:(()=>void)|undefined;
  const projected:HTMLElement[]=[];
  const reset=()=>{
    proposed=undefined;content.replaceChildren();message.textContent='';
    for(const node of projected.splice(0))delete node.dataset.whatPreview;
  };
  const close=()=>{
    if(busy)return;
    controller.abort();release?.();reset();
    dialog.close();dialog.remove();
  };
  const collapse=(entry:HTMLInputElement)=>{
    compact={field:entry,old:entry.value};
    active=entry;
    header.textContent=title+' · '+entry.ariaLabel;
    dialog.classList.add('compact');
    entry.parentElement?.classList.add('picking');
    entry.focus();entry.select();
  };
  const restore=(accept:boolean)=>{
    if(!compact)return;
    const {field,old}=compact;
    if(!accept)field.value=old;
    compact=undefined;
    header.textContent=title;
    dialog.classList.remove('compact');
    field.parentElement?.classList.remove('picking');
    field.focus();
  };
  function make(name:string,value='',kind:'ref'|'number'='ref',holder:HTMLElement=fields){
    const entry=input(name,value,kind==='ref'?'text':'number');
    entry.placeholder='';
    const row=element('label','sheet-what-field');
    row.append(element('span','',name),entry);
    if(kind==='ref'){
      const pick=button(t('从工作表选择','Select on sheet')+' · '+name,ev=>{
        ev.preventDefault();
        if(compact)restore(true);else collapse(entry);
      },'scan');
      row.append(pick);
      entry.onfocus=()=>{active=entry};
      entry.onchange=()=>{entry.value=absolute(entry.value.trim())};
    }else{
      entry.step='any';
      entry.onfocus=()=>{active=undefined};
    }
    holder.append(row);
    return entry;
  }
  const options=element('details','sheet-what-options');
  options.append(element('summary','',seek?t('试算范围','Search interval'):t('模拟表区域','Table range')));
  const first=make(seek?t('目标单元格','Set cell'):t('输入行变量的引用单元格','Row input cell'),seek?absolute(selection.cell):'');
  const goal=seek?make(t('目标值','To value'),'','number'):undefined;
  const second=make(seek?t('可变单元格','By changing cell'):t('输入列变量的引用单元格','Column input cell'));
  const minimum=seek?make(t('试算下界','Minimum'),'','number',options):undefined;
  const maximum=seek?make(t('试算上界','Maximum'),'','number',options):undefined;
  const area=seek?undefined:make(t('模拟表区域','Table range'),selection.range,'ref',options);
  if(!seek&&!selection.range.includes(':'))options.open=true;
  fields.append(options);
  fields.oninput=reset;
  const read=(params:Fields)=>session.preview({view:'what-if',sheetId,...params},signal);
  function reference(entry:HTMLInputElement){
    const value=entry.value.trim().toUpperCase();
    if(!/^\$?[A-Z]{1,3}\$?[1-9]\d*$/u.test(value))throw Error(t('请输入有效的单元格引用。','Enter a valid cell reference.'));
    return value.replaceAll('$','');
  }
  async function table(preview:boolean) {
    if(!first.value.trim()&&!second.value.trim())throw Error(t('可变单元格引用无效。','Invalid input cell reference.'));
    const row=first.value.trim()?reference(first):'';
    const col=second.value.trim()?reference(second):'';
    if (!area) throw new Error('Missing XLSX data table range');
    const params={range:area.value.toUpperCase().replaceAll('$','').trim(),orientation:row&&col?'two':row?'row':'column',
      input1:row||col,...(row&&col?{input2:col}:{})};
    const {result,version}=await read({action:'table',...params});
    const plan:Planned={version,command:{kind:'sheet.createWhatIfTable',sheetId,...params}};
    if(!preview)return commit(plan);
    const grid=element('table'),body=element('tbody');
    if(!isList(result.rows)||!result.rows.every(isList))throw new TypeError('Invalid what-if table rows');
    for(const values of result.rows){
      const tr=element('tr');
      tr.append(...values.map(value=>element('td','',String(value))));
      body.append(tr);
    }
    grid.append(body);content.replaceChildren(element('strong','',String(result.range)),grid);
    proposed=plan;
  }
  function project(ref:string,value:unknown){
    const node=document.querySelector<HTMLElement>('.worksheet-grid:not([hidden]) td[data-cell="'+ref+'"]');
    if(node){node.dataset.whatPreview=numeric(value);projected.push(node)}
  }
  async function solve(){
    const target=reference(first),inputCell=reference(second);
    if(!goal?.value||!Number.isFinite(goal.valueAsNumber))throw Error(t('请输入有效的目标值。','Enter a numeric target.'));
    const params={target,input:inputCell,goal:goal.valueAsNumber};
    if (!minimum || !maximum) throw new Error('Missing goal seek bounds');
    const automatic=!minimum.value&&!maximum.value;
    if(!automatic&&(!minimum.value||!maximum.value))throw Error(t('请同时输入上下界。','Enter both bounds.'));
    const interval=automatic?{}:{minimum:minimum.valueAsNumber,maximum:maximum.valueAsNumber};
    const visible=Array.from(document.querySelectorAll<HTMLElement>('.worksheet-grid:not([hidden]) td[data-cell]'),cell=>cell.dataset.cell);
    const {result,version}=await read({action:'seek',...params,...interval,visible});
    if(result.found===true){
      proposed={version,command:{kind:'sheet.applyGoalSeek',sheetId,...params,...(automatic?
        {minimum:Number(result.minimum),maximum:Number(result.maximum)}:interval),proposed:Number(result.proposed)}};
      release?.();release=undefined;
      header.textContent=t('单变量求解状态','Goal Seek status');
      fields.hidden=true;
      dialog.close();dialog.showModal();
      const found=element('p','',t('对单元格 '+target+' 进行单变量求解，求得一个解。','Goal Seek found a solution for '+target+'.'));
      found.dataset.proposed=String(result.proposed);
      content.append(found,element('p','',t('目标值：','Target value: ')+numeric(params.goal)),
        element('p','',t('当前值：','Current value: ')+numeric(result.result)),
        element('p','muted',inputCell+'　'+numeric(result.current)+' → '+numeric(result.proposed)));
      project(inputCell,result.proposed);
      for(const item of readGoalPreview(result.preview??[]))project(item.ref,item.value);
      return;
    }
    options.open=true;
    message.textContent=t('未找到解，请调整试算范围。','No solution found. Adjust the search interval.');
  }
  async function commit(plan:Planned){
    await session.submit(plan.command,plan.version);
    busy=false;close();
  }
  async function run(preview=false){
    if(busy)return;
    if(compact){restore(true);return}
    busy=true;dialog.inert=true;message.textContent='';
    try{
      if(proposed&&!preview)await commit(proposed);
      else if(seek)await solve();
      else await table(preview);
    }catch(error){message.textContent=error instanceof Error?error.message:String(error)}
    finally{busy=false;dialog.inert=false}
  }
  const dismiss=()=>compact?restore(false):close();
  if(!seek)actions.append(button(t('预览','Preview'),()=>void run(true)));
  actions.append(button(cancel,dismiss),button(ok,()=>void run(),undefined,'primary-button'));
  dialog.append(header,fields,content,message,actions);
  dialog.oncancel=event=>{event.preventDefault();dismiss()};
  window.addEventListener('keydown',event=>{
    if(event.isComposing||!['Enter','Escape'].includes(event.key))return;
    if(event.key==='Enter'&&event.target instanceof HTMLElement&&event.target.closest('button,summary'))return;
    event.preventDefault();event.stopImmediatePropagation();
    if(event.key==='Enter')void run();else dismiss();
  },{capture:true,signal});
  window.addEventListener('pointerdown',event=>{
    if(event.target instanceof Element&&!dialog.contains(event.target)&&!event.target.closest('.worksheet-grid')&&!dialog.matches(':modal'))close();
  },{capture:true,signal});
  app.popups.closeAll();
  document.body.append(dialog);dialog.show();
  release=session.pick(value=>{
    if(active&&!busy){
      const next=absolute(value);
      if(active.value!==next){reset();active.value=next}
    }
  });
  first.focus();first.select();
}
