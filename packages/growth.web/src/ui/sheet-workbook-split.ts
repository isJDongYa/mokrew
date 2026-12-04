import { button, element, field, input } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption, Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

type Group = { name:string; rows:number };
type SplitPlan = { revision:number; groups:Group[]; commands:Fields[] };

export function openSheetWorkbookSplit(app:Workbench, anchor:HTMLElement, range:string,
  read:(criteria:Fields,signal:AbortSignal)=>Promise<SplitPlan>,
  write:(plan:SplitPlan)=>Promise<boolean>):void {
  const label = (caption:Caption)=>officeLabel(app,caption);
  const panel = element('div','menu form-popover sheet-workbook-split');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',label(['分拆工作表','Split worksheet']));
  const form = element('form');
  const sourceLabel = label(['源范围','Source range']);
  const source = input(sourceLabel,range);
  const columnLabel = label(['分组列（在选区内的位置）','Group column position within the source']);
  const groupColumn = input(columnLabel,'1','number');
  groupColumn.min = '1';
  const prefixLabel = label(['结果工作表名前缀','Result sheet name prefix']);
  const prefix = input(prefixLabel);
  const headerLabel = label(['复制首行标题','Copy the first row as headings']);
  const header = input(headerLabel,'','checkbox');
  header.checked = true;
  const title = element('header','sheet-find-title',label(['分拆工作表','Split worksheet']));
  const inputs = element('div','sheet-data-options');
  inputs.append(field(sourceLabel,source),field(columnLabel,groupColumn),field(prefixLabel,prefix),field(headerLabel,header));
  const results = element('ul','sheet-workbook-split-results');
  results.setAttribute('aria-label',label(['拟创建的工作表','New worksheet preview']));
  const status = element('output','sheet-find-status');
  status.setAttribute('aria-live','polite');
  const actions = element('div','sheet-data-actions');
  const preview = button(label(['预览分拆','Preview split']),()=>app.act(refresh));
  const apply = button(label(['创建工作表','Create worksheets']),()=>app.act(commit),undefined,'primary-button');
  actions.append(button(app.tr('close'),()=>app.popups.close(true)),preview,apply);
  form.append(inputs,status,results,actions);
  panel.append(title,form);
  let plan:SplitPlan|undefined;
  let pending:AbortController|undefined;
  let applying = false;
  function clear():void {
    pending?.abort();
    pending=undefined;
    plan=undefined;
    apply.disabled=true;
    results.replaceChildren();
    status.textContent='';
  }
  async function refresh():Promise<void> {
    if (applying) return;
    clear();
    const request = new AbortController();
    pending=request;
    try {
      const projected = await read({range:source.value,keyColumn:Number(groupColumn.value),header:header.checked,prefix:prefix.value},request.signal);
      if (request.signal.aborted || !panel.isConnected) return;
      plan=projected;
      status.textContent = projected.groups.length ? String(projected.groups.length)+' '+label(['张工作表','worksheets'])
        : label(['所选列需要至少两个不同的分组值。','The selected column needs at least two different group values.']);
      status.dataset.splitGroups = String(projected.groups.length);
      results.replaceChildren(...projected.groups.map(group=>{
        const row = element('li','',group.name);
        row.dataset.splitSheet=group.name;
        row.append(element('small','',String(group.rows)+' '+label(['行','rows'])));
        return row;
      }));
      apply.disabled=!projected.commands.length;
    } catch(error) {
      if (!request.signal.aborted) throw error;
    }
  }
  async function commit():Promise<void> {
    if (!plan?.commands.length || applying) return;
    applying=true;
    apply.disabled=preview.disabled=true;
    try { if (await write(plan)) app.popups.close(true) }
    finally { applying=false; preview.disabled=false; apply.disabled=!plan?.commands.length }
  }
  form.addEventListener('input',clear);
  form.addEventListener('submit',event=>{event.preventDefault();app.act(refresh)});
  apply.disabled=true;
  const rect=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,Math.min(rect.left,innerWidth-430)),rect.bottom,0,0),
    panel,true,false,'bottom',()=>pending?.abort());
}
