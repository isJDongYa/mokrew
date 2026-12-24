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
import type { SpreadsheetEdit } from './sheet-workbench.js';
import { booleanFields, isSheetList } from './sheet-inputs.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { ConsolidationContext } from './sheet-consolidate.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Fields=Record<string,unknown>;
type Settings={range:string;schema:unknown[];summaryBelow:boolean;hasSubtotals:boolean};
function subtotalSettings(value: Fields): value is Settings {
  return typeof value.range === 'string' && isSheetList(value.schema)
    && booleanFields(value,'summaryBelow','hasSubtotals');
}

const functions=[
  ['SUM','求和','Sum'],['COUNTA','计数','Count'],['AVERAGE','平均值','Average'],
  ['MAX','最大值','Max'],['MIN','最小值','Min'],['PRODUCT','乘积','Product'],
  ['COUNT','计数值','Count numbers'],['STDEV','标准偏差','StdDev'],['STDEVP','总体标准偏差','StdDevp'],
  ['VAR','方差','Var'],['VARP','总体方差','Varp'],
] as const;
const accepted=new WeakMap<Workbench,Map<string,{operation:string;pageBreaks:boolean}>>();

export function openInPlaceSubtotal(app:Workbench,sheetId:string,range:string,
    read:(query:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(edit:SpreadsheetEdit)=>Promise<void>,
    locate:(cell:string,end?:string)=>void,openReport:()=>void,context?:ConsolidationContext) {
  const chinese=app.language.startsWith('zh');
  const t=(zh:string,en:string)=>chinese?zh:en;
  const title=t('分类汇总','Subtotal');
  const key=JSON.stringify([context?.scope.id,sheetId]);
  const memory=accepted.get(app)??new Map<string,{operation:string;pageBreaks:boolean}>();
  if(context)accepted.set(app,memory);
  const old=memory.get(key);
  const panel=element('div','menu sheet-analysis-tool sheet-subtotal');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const pending=new AbortController();
  const request={view:'categorizedSubtotal',sheetId,range,inPlace:true};
  const revision=context?.revision();
  const current=()=>!context||revision!==undefined&&context.revision()===revision;
  const stale=()=>Error(t('工作簿已更改，请重新打开分类汇总。','The workbook changed. Reopen Subtotal.'));
  let settings:Settings|undefined;
  let busy=false;
  const form=element('form');
  const head=element('div','sheet-subtotal-title');
  const status=element('div','sheet-subtotal-status');
  status.setAttribute('role','status');
  const close=()=>{if(!busy)app.popups.close(true)};
  const exit=button(app.tr('close'),close,'x');
  const report=button(t('生成独立汇总报表','Create a separate subtotal report'),()=>{
    if(busy)return;
    close();openReport();
  },'list-tree');
  head.append(exit,element('strong','',title),report);

  function chooser(name:string,label:string) {
    const field=element('label');
    const select=element('select');
    select.setAttribute('aria-label',name);
    field.append(element('span','',label),select);
    return {field,select};
  }
  function check(name:string,initial:boolean,label=name) {
    const item=element('label');
    const control=element('input');
    control.type='checkbox';control.checked=initial;control.setAttribute('aria-label',name);
    item.append(control,element('span','',label));
    return {item,control};
  }
  const group=chooser(t('分类字段','At each change in'),t('分类字段(A)','At each change in'));
  const operation=chooser(t('汇总方式','Use function'),t('汇总方式(U)','Use function'));
  for(const [value,zh,en] of functions)operation.select.add(new Option(t(zh,en),value));
  operation.select.value=old?.operation??'SUM';
  const top=element('div','sheet-subtotal-fields');
  top.append(group.field,operation.field);
  const choices=element('div','sheet-subtotal-columns');
  choices.setAttribute('role','group');choices.setAttribute('aria-label',t('选定汇总项','Add subtotal to'));
  const replace=check(t('替换当前分类汇总','Replace current subtotals'),true,t('替换当前分类汇总(C)','Replace current subtotals'));
  const pages=check(t('每组数据分页','Page break between groups'),old?.pageBreaks??false,t('每组数据分页(P)','Page break between groups'));
  const below=check(t('汇总结果显示在数据下方','Summary below data'),true,t('汇总结果显示在数据下方(S)','Summary below data'));
  const actions=element('div','sheet-subtotal-actions');
  const remove=button(t('全部删除','Remove all'),()=>void commit(true));
  remove.textContent=t('全部删除(R)','Remove all');
  const cancel=button(t('取消','Cancel'),close);
  const submit=element('button','primary-button',t('确定','OK'));
  submit.type='submit';
  actions.append(remove,cancel,submit);
  form.append(top,element('div','sheet-subtotal-legend',t('选定汇总项(D)','Add subtotal to')),choices,
    replace.item,pages.item,below.item,status,actions);
  panel.append(head,form);

  function selected() {
    return Array.from(choices.querySelectorAll<HTMLInputElement>('input:checked'),c=>Number(c.dataset.analysisColumn));
  }
  function update() {
    const disabled=busy||!settings;
    submit.disabled=disabled||!selected().length;
    remove.disabled=disabled;
    report.disabled=cancel.disabled=exit.disabled=busy;
    group.select.disabled=operation.select.disabled=replace.control.disabled=pages.control.disabled=disabled;
    const appending=settings?.hasSubtotals===true&&!replace.control.checked;
    below.control.disabled=disabled||appending;
    if(appending && settings)below.control.checked=settings.summaryBelow;
    choices.inert=disabled;
  }
  function fail(error:unknown) {
    if(!pending.signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
  }
  async function load(){
    try{
      const response=await read({...request,settingsOnly:true},pending.signal);
      if (!subtotalSettings(response)) throw new Error('Invalid subtotal settings');
      if(pending.signal.aborted)return;
      if(!current())throw stale();
      settings=response;
      panel.dataset.range=response.range;
      below.control.checked=response.summaryBelow;
      response.schema.forEach((value,i)=>{
        const name=value===null||value==='' ? t('第 '+(i+1)+' 列','Column '+(i+1)) : String(value);
        group.select.add(new Option(name,String(i+1)));
        const entry=check(name,i===response.schema.length-1);
        entry.control.dataset.analysisColumn=String(i+1);
        entry.item.title=name;
        choices.append(entry.item);
      });
      update();
    }catch(error){fail(error)}
  }
  async function commit(clear:boolean) {
    if(!settings||busy||!clear&&!selected().length)return;
    const operationName=operation.select.value;
    const options=clear ? {remove:true} : {groupColumn:Number(group.select.value),columns:selected(),
      operation:operationName,replace:replace.control.checked,pageBreaks:pages.control.checked,
      summaryBelow:below.control.checked,language:chinese?'zh':'en'};
    const edit={sheetId,inPlace:true,range:settings.range,...options};
    busy=true;update();
    status.textContent=t('正在处理…','Applying…');
    try {
      if(!current())throw stale();
      const preview=await read({...edit,view:request.view},pending.signal);
      if(pending.signal.aborted)return;
      if(!current())throw stale();
      if(preview.changed)await apply({kind:'sheet.categorizedSubtotal',...edit});
      if(!clear)memory.set(key,{operation:operationName,pageBreaks:pages.control.checked});
      if(panel.isConnected)app.popups.close(true);
      if(preview.changed && typeof preview.destination==='string'){
        const [first,last]=preview.destination.split(':');
        if(first)locate(first,last);
      }
    } catch(error) {
      busy=false;update();fail(error);
    }
  }

  form.onsubmit=event=>{event.preventDefault();void commit(false)};
  form.onchange=()=>{status.textContent='';update()};
  form.onkeydown=event=>{
    if(!event.altKey || busy || !settings)return;
    const code=event.code;
    const shortcuts:Record<string,HTMLElement|undefined>={
      KeyA:group.select,KeyU:operation.select,KeyD:choices.querySelector('input')??undefined,
      KeyC:replace.control,KeyP:pages.control,KeyS:below.control,KeyR:remove,
    };
    const node=shortcuts[code];
    if(!node)return;
    event.preventDefault();
    if(['KeyA','KeyU','KeyD'].includes(code))node.focus();else node.click();
  };
  update();
  app.popups.open(new DOMRect(Math.max(8,innerWidth/2-172),Math.max(8,innerHeight/2-217),0,0),
    panel,true,false,'bottom',()=>pending.abort());
  void load();
}
