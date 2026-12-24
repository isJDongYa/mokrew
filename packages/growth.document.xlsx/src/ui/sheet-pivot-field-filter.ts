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
import { recordsOf, textFields } from './sheet-inputs.js';
import type { SheetSelection } from './sheet-workbench.js';
import { button, element, field, textButton } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Member = { index:number; label:string|null; selected:boolean };
type PivotField = { index:number; name:string; items:Member[]; contiguousDates?:boolean };
type FilterView = { id:string; name:string; fields:PivotField[]; error?:string };

function pivotFilter(value: Fields): value is FilterView {
  return textFields(value,'id','name') && recordsOf(value.fields, field =>
    typeof field.index === 'number' && typeof field.name === 'string'
    && (field.contiguousDates === undefined || typeof field.contiguousDates === 'boolean')
    && recordsOf(field.items, item => typeof item.index === 'number' && typeof item.selected === 'boolean'
      && (item.label === null || typeof item.label === 'string')));
}

export function openSheetPivotFieldFilter(app:Workbench,anchor:HTMLElement,selection:SheetSelection,
  read:(query:Fields,signal:AbortSignal)=>Promise<Fields>,apply:(command:Fields)=>Promise<void>,initial?:number): void {
  const local=(zh:string,en:string)=>app.language.startsWith('zh')?zh:en;
  const title=local('透视字段筛选','Pivot field filter');
  const panel=element('div','menu form-popover sheet-pivot-field-filter');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const content=element('div','sheet-pivot-panel-content');
  const dropdown=element('select');
  const fieldLabel=local('字段','Field');
  dropdown.setAttribute('aria-label',fieldLabel);
  const picker=field(fieldLabel,dropdown);
  picker.hidden=true;
  const list=element('div','sheet-pivot-filter-members');
  list.setAttribute('role','group');
  list.setAttribute('aria-label',local('字段成员','Field members'));
  const status=element('p','muted sheet-data-status',local('正在读取透视字段…','Reading pivot fields…'));
  status.setAttribute('role','status');
  const actions=element('div','sheet-data-actions');
  const reset=textButton(local('清除此字段筛选','Clear this field filter'),()=>{
    const field=activeField();
    if(!field||busy)return;
    selected.set(field.index,new Set(field.items.map(item=>item.index)));
    paintMembers();
  },'filter-x');
  const save=textButton(local('应用筛选','Apply filter'),()=>void commit(),'check');
  reset.disabled=save.disabled=true;
  actions.append(button(app.tr('close'),()=>app.popups.close(true),'x'),reset,save);
  content.append(element('strong','',title),picker,list,status,actions);
  panel.append(content);
  const controller=new AbortController();
  const selected=new Map<number,Set<number>>();
  let model:FilterView|undefined;
  let busy=false;
  const activeField=()=>model?.fields.find(item=>item.index===Number(dropdown.value));
  dropdown.addEventListener('change',paintMembers);
  app.popups.open(anchor.getBoundingClientRect(),panel,true,false,'bottom',()=>controller.abort());
  void read({view:'pivotFieldFilter',sheetId:selection.sheet,cell:selection.cell},controller.signal).then(result=>{
    if(controller.signal.aborted)return;
    if(typeof result.error === 'string'){status.textContent=result.error;return}
    if (!pivotFilter(result)) throw new Error('Invalid PivotTable filter');
    const view=result;
    model=view;
    for(const entry of view.fields){
      selected.set(entry.index,new Set(entry.items.filter(item=>item.selected).map(item=>item.index)));
      dropdown.add(new Option(entry.name,String(entry.index)));
    }
    if(initial!==undefined&&view.fields.some(f=>f.index===initial))dropdown.value=String(initial);
    picker.hidden=false;
    paintMembers();
  }).catch(report);

  function report(error:unknown):void {
    if(!controller.signal.aborted)status.textContent=error instanceof Error?error.message:String(error);
  }
  function changes():PivotField[] {
    return model?.fields.filter(entry=>entry.items.some(item=>item.selected!==selected.get(entry.index)?.has(item.index)))??[];
  }
  function update():void {
    const entry=activeField();
    const missing=model?.fields.find(item=>!selected.get(item.index)?.size);
    const members=selected.get(entry?.index??-1);
    dropdown.disabled=busy;
    list.toggleAttribute('inert',busy);
    reset.disabled=busy||!entry||members?.size===entry.items.length;
    const dates=entry?.contiguousDates ? entry.items.map(item=>({day:item.label?.slice(0,10)??'',included:members?.has(item.index)})) : [];
    const days=dates.filter(item=>item.included).map(item=>item.day).sort();
    const gap=days.length && dates.some(item=>!item.included && item.day>=itemAt(days, 0) && item.day<=itemAt(days,days.length-1));
    save.disabled=busy||!model||Boolean(missing||gap)||!changes().length;
    status.textContent=missing ? local('至少保留一个成员 · ','Select at least one member · ')+missing.name
      : gap ? local('请选择连续的时间线日期范围','Select a continuous date range for this timeline') : model?.name??'';
  }
  function paintMembers():void {
    const entry=activeField();
    if(!entry)return;
    const members=selected.get(entry.index);
    if(!members)return;
    const rows=document.createDocumentFragment();
    for(const member of entry.items){
      const box=element('input');
      box.type='checkbox';
      box.checked=members.has(member.index);
      const label=member.label===null ? local('（空白）','(Blank)') : member.label==='' ? local('（空文本）','(Empty text)') : member.label;
      const row=element('label','sheet-data-check');
      box.dataset.pivotMember=String(member.index);
      box.setAttribute('aria-label',label);
      box.addEventListener('change',()=>{
        if(box.checked)members.add(member.index);
        else members.delete(member.index);
        update();
      });
      row.append(box,element('span','',label));
      rows.append(row);
    }
    list.replaceChildren(rows);
    update();
  }
  async function commit():Promise<void> {
    if(!model||save.disabled)return;
    const filters=changes().map(entry=>({field:entry.index,items:[...(selected.get(entry.index)??[])]}));
    busy=true;
    update();
    try {
      await apply({kind:'sheet.filterPivotField',sheetId:selection.sheet,pivotId:model.id,filters});
      if(!controller.signal.aborted)app.popups.close(true);
    } catch(error) {
      busy=false;
      update();
      report(error);
    }
  }
}
