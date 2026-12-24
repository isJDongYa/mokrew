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
import { isStringList, isSheetList, isSheetRecord, recordsOf, textFields, optionalText } from './sheet-inputs.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Fields = Record<string,unknown>;
type RecordField = {index:number; header:string; type:'text'|'number'|'logical'|'date'|'calculated'; formula?:string};
type RecordOutput = {range:string; table?:{name:string; range:string}; fields:RecordField[];
  records:{row:number;values:unknown[]}[]; destination:string; blockers:string[]};
function recordOutput(value: Fields): value is RecordOutput {
  return textFields(value,'range','destination') && isStringList(value.blockers)
    && (value.table === undefined || isSheetRecord(value.table) && textFields(value.table, 'name', 'range'))
    && recordsOf(value.fields, item => typeof item.index === 'number' && typeof item.header === 'string'
      && optionalText(item.formula) && (item.type === 'text' || item.type === 'number' || item.type === 'logical'
        || item.type === 'date' || item.type === 'calculated'))
    && recordsOf(value.records, item => typeof item.row === 'number' && isSheetList(item.values));
}

type Control = HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement;

export function openSheetRecordForm(app: Workbench, anchor: HTMLElement, sheetId: string, range: string,
  read: (query:Fields,signal:AbortSignal)=>Promise<Fields>, apply:(command:SpreadsheetEdit)=>Promise<void>, locate:(address:string)=>void):void {
  const local = (zh:string,en:string) => app.language.startsWith('zh') ? zh : en;
  const title=local('录入记录单','Data form');
  const panel=element('div','menu form-popover sheet-data-tool sheet-record-form');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const form=element('form');
  const sourceLabel=local('数据范围','Data range');
  const source=input(sourceLabel,range);
  source.setAttribute('aria-label',sourceLabel);
  const sourceLine=element('div','sheet-data-options');
  const refresh=button(local('读取区域','Load range'),()=>void load());
  sourceLine.append(field(sourceLabel,source),refresh);
  const recordLine=element('div','sheet-data-actions sheet-record-navigation');
  const counter=element('span','muted');
  const previous=button(local('上一条记录','Previous record'),()=>show(position-1));
  const next=button(local('下一条记录','Next record'),()=>show(position+1));
  const newRecord=button(local('新记录','New record'),()=>show(result?.records.length ?? 0));
  recordLine.append(counter,previous,next,newRecord);
  const body=element('div','sheet-record-fields');
  const target=element('div','muted');
  const status=element('div','sheet-data-status muted');
  status.setAttribute('role','status');
  const actions=element('div','sheet-data-actions');
  const submit=element('button','primary-button',local('追加记录','Add record'));
  submit.type='submit';
  submit.disabled=true;
  actions.append(button(app.tr('close'),()=>app.popups.close(true)),submit);
  form.append(sourceLine,recordLine,body,target,status,actions);
  panel.append(element('strong','',title),form);
  let result:RecordOutput|undefined;
  let request:AbortController|undefined;
  let position=0;
  let pending=false;
  let sourceRange=range;
  const draft=new Map<number,string>();
  let controls:Control[]=[];

  function show(index:number) {
    if (!result || index<0 || index>result.records.length || pending) return;
    position=index;
    controls=[];
    body.replaceChildren();
    const record=result.records[position];
    const blank=!record;
    counter.textContent=record ? local(`第 ${position+1} / ${result.records.length} 条`,`Record ${position+1} / ${result.records.length}`)
      : local(`新记录 · 已有 ${result.records.length} 条`,`New record · ${result.records.length} existing`);
    recordLine.hidden=false;
    previous.disabled=position===0;
    next.disabled=blank;
    newRecord.disabled=blank;
    submit.disabled=!blank || result.blockers.length>0;
    target.textContent=result.table ? `${result.table.name} · ${result.range} · ${result.destination}` : `${result.range} · ${result.destination}`;
    status.textContent=result.blockers.join(' · ');
    for (const column of result.fields) {
      const value=record?.values[column.index];
      const initial=blank ? draft.get(column.index) ?? '' : value===null || value===undefined ? '' : String(value);
      let control:Control;
      if (column.type==='calculated') {
        control=input(local('自动计算','Calculated automatically'),initial);
        control.readOnly=true;
        if (column.formula) control.title='='+column.formula;
      } else if (column.type==='logical') {
        control=element('select');
        control.append(new Option(local('空值','Blank'),''),new Option('TRUE','true'),new Option('FALSE','false'));
        control.value=initial;
        control.disabled=!blank;
      } else if (column.type==='text') {
        control=element('textarea');
        control.rows=1;
        control.value=initial;
        control.readOnly=!blank;
      } else {
        control=input(column.header,initial,column.type);
        if (column.type==='number') control.step='any';
        control.readOnly=!blank;
      }
      control.setAttribute('aria-label',column.header);
      if (column.type!=='calculated' && blank) {
        controls.push(control);
        control.addEventListener('input',()=>draft.set(column.index,control.value));
      }
      body.append(field(column.header,control));
    }
  }

  async function load() {
    if (pending) return;
    request?.abort();
    const current=new AbortController();
    request=current;
    sourceRange=source.value.trim().toUpperCase();
    result=undefined;
    draft.clear();
    recordLine.hidden=true;
    body.replaceChildren();
    target.textContent='';
    submit.disabled=true;
    status.textContent=local('正在读取区域…','Loading range…');
    try {
      const response=await read({view:'recordForm',sheetId,range:sourceRange},current.signal);
      if (current.signal.aborted) return;
      if (!recordOutput(response)) throw new Error('Invalid worksheet record form');
      result=response;
      show(result.records.length);
    } catch (error) {
      if (!current.signal.aborted) status.textContent=error instanceof Error ? error.message : String(error);
    }
  }

  form.addEventListener('submit',event=>{
    event.preventDefault();
    if (event.submitter!==submit || !result || pending || submit.disabled) {
      if (document.activeElement===source) void load();
      return;
    }
    const destination=result.destination;
    const values=controls.map(control=>control.value);
    pending=true;
    submit.disabled=true;
    void apply({kind:'sheet.appendRecord',sheetId,range:sourceRange,destination,values}).then(()=>{
      if (!panel.isConnected) return;
      app.popups.close(true);
      locate(destination);
    }).catch((error: unknown)=>{
      pending=false;
      submit.disabled=false;
      if (panel.isConnected) status.textContent=error instanceof Error ? error.message : String(error);
    });
  });
  const positionRect=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,Math.min(positionRect.left,innerWidth-515)),positionRect.bottom,0,0),
    panel,true,false,'bottom',()=>request?.abort());
  void load();
}
