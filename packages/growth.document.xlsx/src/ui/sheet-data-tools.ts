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
import { readDuplicates } from './sheet-action-results.js';
import { openSplitWizard } from './sheet-split-wizard.js';
import type { RangePicker } from './sheet-page-setup.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { type SheetWhatIfTool } from './sheet-what-if.js';
import type { SheetAnalysisTool } from './sheet-analysis-tools.js';
import { sheetAddress, sheetColumn } from '@mokrew/document/sheet-layout';

type Fields = Record<string, unknown>;
export type SheetDataTool = 'split' | 'smartSplit' | 'remove' | 'inspect' | 'records' | 'pivot' | 'tablePivot' | 'pivotChart' | 'pivotDetails' | 'pivotFields' | 'compareRanges' | 'appendSheets' | 'pivotDock' | 'pivotDesign' | 'pivotFieldFilter' | 'pivotSlicer' | 'smartFill' | 'splitWorksheet' | 'formulaSteps' | 'formulaGroup' | 'freezeFormula' | 'solver' | 'spelling' | SheetAnalysisTool | SheetWhatIfTool;
type ToolOutput = ReturnType<typeof readDuplicates>;

export function openSheetDataTool(app: Workbench, anchor: HTMLElement, mode: Exclude<SheetDataTool,'records' | 'pivot' | 'tablePivot' | 'pivotChart' | 'pivotDetails' | 'pivotFields' | 'compareRanges' | 'appendSheets' | 'pivotDock' | 'pivotDesign' | 'pivotFieldFilter' | 'pivotSlicer' | 'smartFill' | 'splitWorksheet' | 'formulaSteps' | 'formulaGroup' | 'freezeFormula' | 'solver' | 'spelling' | SheetAnalysisTool | SheetWhatIfTool>, sheetId: string, range: string,
  read: (query: Fields, signal: AbortSignal) => Promise<Fields>, apply: (command: SpreadsheetEdit) => Promise<void>,
  locate: (cell:string) => void, pick:RangePicker): void {
  const local = (zh:string,en:string) => app.language.startsWith('zh') ? zh : en;
  if(mode==='split'||mode==='smartSplit')return openSplitWizard(app,sheetId,range,mode==='smartSplit',read,apply,pick);
  const label = mode==='remove'
    ? local('删除重复项','Remove duplicates') : local('检查重复值','Inspect duplicate values');
  const view = mode==='remove' ? 'duplicateRows' : 'duplicateCells';
  const panel = element('div','menu form-popover sheet-data-tool');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label);
  const form=element('form');
  const top=element('div','sheet-data-options');
  const body=element('div','sheet-data-preview');
  body.setAttribute('aria-live','polite');
  const status=element('div','sheet-data-status muted');
  status.setAttribute('role','status');
  const source=input(local('源范围','Source range'),range);
  function check(caption:string, initial:boolean) {
    const box=element('input');
    box.type='checkbox';
    box.checked=initial;
    const item=element('label','sheet-data-check');
    item.append(box,element('span','',caption));
    return {box,item};
  }
  const head=check(local('数据包含表头','Data has headers'),true);
  const letterCase=check(local('区分大小写','Match case'),false);
  const blanks=check(local('包含空值','Include blanks'),true);
  const keyColumns=element('fieldset','sheet-data-keys');
  const keyLabel=element('legend','',local('参与判重的列','Columns used for duplicate keys'));
  keyColumns.append(keyLabel);
  let selectedKeys:number[]|undefined;
  let request:AbortController|undefined;
  let currentQuery:ReturnType<typeof query>|undefined;
  let applying=false;
  top.append(field(local('源范围','Source range'),source));
  top.append(...(mode==='remove' ? [head.item,letterCase.item,keyColumns] : [letterCase.item,blanks.item]));
  const actions=element('div','sheet-data-actions');
  const submit=element('button','primary-button',local('删除重复项','Remove duplicates'));
  submit.type='submit';
  submit.disabled=true;
  const preview=button(local('刷新预览','Refresh preview'),()=>void refresh());
  const close=button(app.tr('close'),()=>app.popups.close(true));
  actions.append(close,preview);
  if (mode!=='inspect') actions.append(submit);
  form.append(top,body,status,actions);
  panel.append(element('strong','',label),form);
  const display = (value:unknown) => value===null || value===undefined || value==='' ? local('空值','Blank')
    : String(value);
  function query() {
    const base={view,sheetId,range:source.value.trim().toUpperCase()};
    return {...base,caseSensitive:letterCase.box.checked,
      ...(mode==='remove' ? {hasHeader:head.box.checked,columns:selectedKeys} : {includeBlank:blanks.box.checked})};
  }
  function render(result: ToolOutput) {
    body.replaceChildren();
    if (mode==='remove') {
      keyColumns.replaceChildren(keyLabel);
      const start=sheetAddress(source.value.trim().split(':')[0]??'')?.column??1;
      for (const [i,value] of (result.headers??[]).entries()) {
        const letter=sheetColumn(start+i);
        const title=letter + (head.box.checked && value!==null ? ' · '+display(value) : '');
        const control=check(title,(result.columns??[]).includes(i+1));
        control.box.dataset.dataKeyColumn=String(i+1);
        control.box.addEventListener('change',()=> {
          selectedKeys=Array.from(keyColumns.querySelectorAll<HTMLInputElement>('input:checked'),box=>Number(box.dataset.dataKeyColumn));
          if (selectedKeys.length) void refresh();
          else {
            // An older response must not restore a now deselected key.
            request?.abort();
            currentQuery=undefined;
            submit.disabled=true;
            body.replaceChildren();
            status.textContent=local('请选择至少一列。','Select at least one column.');
          }
        });
        keyColumns.append(control.item);
      }
      submit.disabled=!result.removed;
      status.textContent=local('保留 ','Retained ') + result.retained + ' · ' + local('删除 ','Removed ') + result.removed;
    } else status.textContent=local('重复值组数 ','Duplicate groups ') + result.total;
    for (const group of result.groups??[]) {
      const line=element('div','sheet-data-duplicate');
      const name=element('strong','',group.values ? group.values.map(display).join(' · ') : display(group.value));
      line.append(name);
      if (group.rows) line.append(element('span','',group.rows.join(', ')));
      for (const cell of group.cells??[]) line.append(button(cell,()=>{app.popups.close();locate(cell)}));
      body.append(line);
    }
  }
  let inferHeader=mode==='remove';
  async function refresh() {
    if (applying) return;
    request?.abort();
    const controller=new AbortController();
    request=controller;
    currentQuery=undefined;
    submit.disabled=true;
    const fields=query();
    try {
      const result=readDuplicates(await read(fields,controller.signal));
      if (controller.signal.aborted) return;
      if(inferHeader){
        inferHeader=false;
        if(result.headers?.some(v=>typeof v==='number'||typeof v==='boolean'||typeof v==='string'&&/^[-+]?\d+(?:\.\d+)?$/u.test(v))){
          head.box.checked=false;
          return void refresh();
        }
      }
      render(result);
      currentQuery=fields;
    } catch(error) {
      if (controller.signal.aborted) return;
      status.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  for (const item of [source,head.box,letterCase.box,blanks.box]) {
    item.addEventListener('change',()=>{
      if(item===source) selectedKeys=undefined;
      void refresh();
    });
  }
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if (submit.disabled || !currentQuery || applying) return;
    const {view:_view,...fields}=currentQuery;
    applying=true;
    submit.disabled=true;
    if(!('columns' in fields)||!fields.columns)return;
    void apply({kind:'sheet.removeDuplicates',...fields,columns:fields.columns}).then(()=> {
      if(panel.isConnected) app.popups.close(true);
    }).catch((error: unknown)=>{
      applying=false;
      submit.disabled=!currentQuery;
      status.textContent=error instanceof Error ? error.message : String(error);
    });
  });
  const position=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,Math.min(position.left,innerWidth-680)),position.bottom,0,0),
    panel,true,false,'bottom',()=>request?.abort());
  void refresh();
}
