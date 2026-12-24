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
import { button, element, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type FormImportRow = {
  name:string;
  values:string[];
  current?:string|string[];
  result:'matched'|'unmatched'|'unavailable'|'invalid';
  masked?:boolean;
  reason?:string;
};
export type PdfFormImportPreview = { format:string; error?:string; ready:boolean; rows:FormImportRow[] };

const results:Record<FormImportRow['result'],Caption>={
  matched:['可导入','Ready'], unmatched:['未找到字段','Field not found'],
  unavailable:['字段不可填写','Field unavailable'], invalid:['值无效','Invalid value'],
};

export function showPdfFormImport(app:Workbench, name:string, plan:PdfFormImportPreview, signal:AbortSignal,
  apply:(names:string[])=>Promise<void>, retry:()=>void):void {
  const local=(caption:Caption)=>officeLabel(app,caption);
  const title=local(['预览表单导入','Preview form import']);
  const dialog=element('dialog','pdf-scan-preview pdf-form-import');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local(['关闭','Close']),()=>dialog.close(),'x'));
  const body=element('div','pdf-form-import-content');
  const matched=plan.rows.filter(row=>row.result==='matched').length;
  body.append(element('p','muted',name+' · '+local([matched+' 个可导入字段',matched+' fields ready'])));
  const layout=element('table');
  const headings=element('tr');
  for (const caption of [['字段','Field'],['当前值','Current value'],['导入值','Imported value'],['状态','Status']] as const) {
    const column=element('th','',local(caption));
    column.scope='col';
    headings.append(column);
  }
  const head=element('thead');
  head.append(headings);
  const rows=element('tbody');
  const selected=new Set<string>();
  const text=(value:string|string[]|undefined,masked?:boolean)=>{
    const display=Array.isArray(value) ? value.join('\n') : value ?? '';
    return display ? masked ? '••••' : display : '—';
  };
  for (const item of plan.rows) {
    const row=element('tr');
    row.dataset.result=item.result;
    const outcome=element('td','',local(results[item.result]));
    if (item.reason) outcome.append(element('small','muted',item.reason));
    const cell=element('td','',item.name);
    if(item.result==='matched') {
      const check=element('input');
      check.type='checkbox';check.checked=true;
      selected.add(item.name);
      check.setAttribute('aria-label',local(['导入字段 ','Import field '])+item.name);
      check.addEventListener('change',()=>{
        if(check.checked)selected.add(item.name);else selected.delete(item.name);
        confirm.disabled=!selected.size || choose.disabled;
      });
      cell.prepend(check);
    }
    row.append(cell,element('td','',text(item.current,item.masked)),
      element('td','',text(item.values,item.masked)),outcome);
    rows.append(row);
  }
  layout.append(head,rows);
  const error=element('p','muted');
  error.textContent=plan.error??'';
  error.hidden=!plan.error;
  error.setAttribute('role','status');
  body.append(layout,error);
  const footer=element('footer','pdf-clean-copy-footer');
  const choose=textButton(local(['更换数据文件','Choose a different file']),()=>{ dialog.close(); retry() },'folder-open');
  const confirm=textButton(local(['导入匹配字段','Import matching fields']),async()=>{
    confirm.disabled=choose.disabled=true;
    error.hidden=true;
    try {
      await apply([...selected]);
      if (!signal.aborted) dialog.close();
    } catch (cause) {
      if (signal.aborted) return;
      error.textContent=cause instanceof Error ? cause.message : String(cause);
      error.hidden=false;
    } finally { confirm.disabled=!selected.size; choose.disabled=false }
  },'download','primary-button');
  confirm.disabled=!plan.ready;
  footer.append(choose,confirm);
  dialog.append(header,body,footer);
  const remove=()=>dialog.remove();
  dialog.addEventListener('close',()=>{ signal.removeEventListener('abort',remove); remove() },{once:true});
  signal.addEventListener('abort',remove,{once:true});
  document.body.append(dialog);
  dialog.showModal();
}
