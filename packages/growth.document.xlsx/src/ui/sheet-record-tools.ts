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
import { strings } from '@mokrew/contracts/field-values';
import type { SheetSelection } from './sheet-workbench.js';
import type { RangePicker } from './sheet-page-setup.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { itemAt, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export function openRecordTools(app:Workbench, compare:boolean, sheets:Fields[], selection:SheetSelection, pick:RangePicker,
    read:(query:Fields,signal:AbortSignal)=>Promise<Fields>, apply:(value:Fields)=>Promise<void>, locate:(sheet:string,ref:string)=>void){
  const t=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const title=compare?t('数据对比','Compare data'):t('按行追加工作表','Append worksheet rows');
  const root=element('dialog','sheet-settings sheet-record-tools');
  root.setAttribute('aria-label',title);
  const body=element('div','sheet-record-sources');
  const result=element('div','sheet-record-result');
  const status=element('div','muted');
  status.setAttribute('role','status');
  const actions=element('div','sheet-settings-actions');
  const name=input(t('新工作表名','New worksheet'),t('追加结果','Appended records'));
  const sources:{sheet:HTMLSelectElement;range:HTMLInputElement}[]=[];
  const choices=sheets.filter(sheet=>sheet.kind==='worksheet');
  let request:AbortController|undefined,plan:Fields|undefined,visited=false;
  function reset(){
    request?.abort();
    result.replaceChildren();
    status.textContent='';
    submit.disabled=true;
    plan=undefined;
  }
  function add(){
    const id=sources.length;
    const caption=compare?id?t('对照','Comparison'):t('基准','Baseline'):t('来源 ','Source ')+(id+1);
    const sheet=element('select');
    sheet.setAttribute('aria-label',caption);
    for(const item of choices)sheet.add(new Option(stringValue(item.name),stringValue(item.id)));
    sheet.value=id ? stringValue(choices.find(item=>!sources.some(row=>row.sheet.value===item.id))?.id)||selection.sheet:selection.sheet;
    const range=input(caption+t('范围',' range'),selection.range);
    const row=element('div','sheet-record-source');
    const model={sheet,range};
    sources.push(model);
    const choose=button(t('选择范围','Select range'),()=>{
      reset();
      const strip=element('div','sheet-setup-picker');
      const picked=input(caption,range.value);
      picked.readOnly=true;
      const restore=pick(value=>{picked.value=value});
      if (!restore)return;
      function finish(use:boolean) {
        if(use)range.value=picked.value;
        strip.remove();restore?.();root.showModal();
      }
      strip.append(picked,button(t('确定','OK'),()=>finish(true)),button(t('取消','Cancel'),()=>finish(false)));
      root.close();
      document.body.append(strip);
    },'scan');
    const update=()=>{choose.disabled=sheet.value!==selection.sheet;reset()};
    sheet.onchange=update;range.oninput=reset;
    row.append(field(caption,sheet),range,choose);
    if(id>1)row.append(button(t('移除','Remove'),()=>{sources.splice(sources.indexOf(model),1);row.remove();reset()},'x'));
    body.append(row);
    update();
  }
  function close(){request?.abort();root.remove();if(visited)locate(selection.sheet,selection.range)}
  function show(data:Fields){
    if(!compare){
      status.textContent=String(data.rows)+t(' 行记录，保留一份标题。',' records with a single header.');
      if (!strings(data.headers)) throw new Error('Invalid record headers');
      result.textContent=data.headers.join('  |  ');
      submit.disabled=false;
      return;
    }
    const diffs=records(data.differences);
    status.textContent=diffs.length+t(' 处差异',' differences');
    if(!diffs.length)return;
    let index=0;
    const output=element('output');
    function update(delta:number) {
      index=(index+delta+diffs.length)%diffs.length;
      const item=itemAt(diffs, index);
      const value=(cell:unknown,f:unknown)=>f?'='+String(f):String(cell??'∅');
      const detail=item.kind==='left'?t('仅基准','Baseline only'):item.kind==='right'?t('仅对照','Comparison only'):t('不同','Different');
      output.textContent=(index+1)+' / '+diffs.length+' · '+detail+' · '+value(item.left,item.leftFormula)+' ↔ '+value(item.right,item.rightFormula);
      output.dataset.kind=String(item.kind);
      for(const [button,key] of [[left,'a'],[right,'b']] as const) {
        button.textContent=stringValue(item[key])||'—';
        button.disabled=!item[key];
      }
    }
    function go(i:number) {
      const ref=stringValue(diffs[index]?.[i?'b':'a']);
      if(!ref)return;
      if(root.matches(':modal')){root.close();root.show();root.classList.add('sheet-compare-floating')}
      visited=true;
      locate(itemAt(sources, i).sheet.value,ref);
    }
    const left=button(t('定位基准','Locate baseline'),()=>go(0));
    const right=button(t('定位对照','Locate comparison'),()=>go(1));
    const move=(delta:number)=>{update(delta);go(diffs[index]?.a?0:1)};
    result.append(output,button(t('上一处','Previous'),()=>move(-1)),left,right,button(t('下一处','Next'),()=>move(1)));
    update(0);
  }
  async function preview(){
    reset();
    const controller=new AbortController();
    request=controller;
    try{
      const data=await read({view:compare?'selection-compare':'selection-append',sheet:selection.sheet,name:name.value,
        sources:sources.map(s=>({sheet:s.sheet.value,range:s.range.value.trim()}))},controller.signal);
      if(controller.signal.aborted)return;
      plan=data;
      show(data);
    } catch(e){if(!controller.signal.aborted)status.textContent=String(e)}
  }
  const submit=button(t('追加到新表','Append to new sheet'),()=>{
    if (!plan || submit.disabled)return;
    submit.disabled=true;
    void apply(plan).then(close).catch((reason: unknown)=>{status.textContent=String(reason)});
  },undefined,'primary-button');
  actions.append(button(t('关闭','Close'),close),button(t('预览','Preview'),()=>void preview()));
  root.append(element('strong','',title),body);
  add();add();
  if (!compare){
    name.oninput=reset;
    root.append(button(t('添加来源','Add source'),add),field(name.placeholder,name));
    actions.append(submit);
  }
  root.append(status,result,actions);
  root.oncancel=close;
  document.body.append(root);
  root.showModal();
}
