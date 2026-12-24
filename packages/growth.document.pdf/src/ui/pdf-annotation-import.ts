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
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const reasons:Record<string,Caption>={
  'missing-page':['目标页不存在','Destination page not found'],
  'missing-parent':['无法定位上级批注','Parent annotation not found'],
  duplicate:['同页名称不唯一','Duplicate name on this page'],
  type:['名称对应其他类型或不可更新','Name belongs to a different type or cannot be updated'],
  locked:['只读或已锁定','Read only or locked'],
};
type AnnotationRow={page:number;reason?:string;name?:string;author?:string;subtype:string;reply?:string;result:'add'|'update'|'conflict'};
export type PdfAnnotationImportPreview={rows:AnnotationRow[];ready:boolean;error?:string};
const captions:Record<AnnotationRow['result'],Caption>={add:['新增','Add'],update:['更新同名批注','Update matching annotation'],conflict:['冲突','Conflict']};

export function showPdfAnnotationImport(app:Workbench,name:string,signal:AbortSignal,
  prepare:(pages:number[]|undefined,signal:AbortSignal)=>Promise<PdfAnnotationImportPreview>,apply:(pages:number[])=>Promise<void>) {
  if (signal.aborted) return;
  const local=(label:Caption)=>officeLabel(app,label);
  const title=local(['预览批注导入','Preview annotation import']);
  const dialog=element('dialog','pdf-scan-preview pdf-form-import pdf-annotation-import');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  const close=button(local(['取消','Cancel']),()=>dialog.close(),'x');
  header.append(element('strong','',title),close);
  const body=element('div','pdf-form-import-content');
  const filters=element('fieldset','pdf-annotation-import-pages');
  const status=element('p','muted');
  status.setAttribute('role','status');
  const table=element('table');
  const headerRow=element('tr');
  for (const label of [['页','Page'],['批注','Annotation'],['作者','Author'],['回复到','Reply to'],['操作','Action']] as const) {
    const cell=element('th','',local(label));cell.scope='col';headerRow.append(cell);
  }
  const head=element('thead'),rows=element('tbody');
  head.append(headerRow);table.append(head,rows);
  body.append(element('p','muted',name),filters,table,status);
  let selected:Set<number>|undefined;
  let request:AbortController|undefined;
  let applying=false;
  const confirm=textButton(local(['导入选定页的批注','Import annotations on selected pages']),()=>app.act(async()=>{
    if (!selected?.size || confirm.disabled || applying) return;
    applying=confirm.disabled=close.disabled=filters.disabled=true;
    try { await apply([...selected]);dialog.close() }
    catch (error) {
      status.textContent=error instanceof Error ? error.message : String(error);
      applying=confirm.disabled=close.disabled=filters.disabled=false;
    }
  }),'download','primary-button');
  const footer=element('footer','pdf-clean-copy-footer');
  footer.append(confirm);
  dialog.append(header,body,footer);
  function paint(result:PdfAnnotationImportPreview):void {
    const pageNumbers=[...new Set(result.rows.map(row=>row.page))].sort((a,b)=>a-b);
    if (!selected) {
      selected=new Set(pageNumbers);
      filters.append(element('legend','',local(['导入页范围','Pages to import'])));
      for (const page of pageNumbers) {
        const count=result.rows.filter(row=>row.page===page).length;
        const label=local(['第 '+page+' 页','Page '+page]);
        const control=input(label,'','checkbox');
        control.checked=true;
        control.addEventListener('change',()=>{
          if (control.checked) selected?.add(page);
          else selected?.delete(page);
          refresh();
        });
        filters.append(field(label+' · '+count,control));
      }
    }
    rows.replaceChildren(...result.rows.map(row=>{
      const item=element('tr');
      item.dataset.result=row.result;item.dataset.page=String(row.page);
      item.toggleAttribute('data-excluded',!selected?.has(row.page));
      const reason=row.reason&&reasons[row.reason];
      const result=local(captions[row.result])+(reason?' · '+local(reason):'');
      for(const value of [String(row.page),row.name || row.subtype,row.author || '—',row.reply || '—',result]) {
        item.append(element('td','',value));
      }
      return item;
    }));
    const scope=result.rows.filter(row=>selected?.has(row.page));
    const count=scope.length,replies=scope.filter(row=>row.reply).length,changes=scope.filter(row=>row.result==='update').length;
    status.textContent=local([count+' 条批注待导入，含 '+replies+' 条回复。更新同名批注 '+changes+' 条。',
      count+' annotations selected, including '+replies+' replies and '+changes+' matching updates.'])+(result.error?' · '+result.error:'');
    confirm.disabled=!result.ready || !count;
  }
  function refresh():void {
    request?.abort();
    confirm.disabled=true;
    if (selected && !selected.size) {
      for (const row of rows.rows) row.dataset.excluded='';
      status.textContent=local(['请选择要导入的页面。','Select the pages to import.']);
      return;
    }
    const owner=request=new AbortController(),cancel=AbortSignal.any([owner.signal,signal]);
    status.textContent=local(['正在检查批注…','Checking annotations…']);
    app.act(async()=>{
      try {
        const result=await prepare(selected && [...selected],cancel);
        if (!cancel.aborted) paint(result);
      } catch (error) {
        if (!cancel.aborted) status.textContent=error instanceof Error ? error.message : String(error);
      }
    });
  }
  const remove=()=>{request?.abort();signal.removeEventListener('abort',remove);dialog.remove()};
  dialog.addEventListener('close',remove,{once:true});
  dialog.addEventListener('cancel',event=>{if(applying)event.preventDefault()});
  signal.addEventListener('abort',remove,{once:true});
  document.body.append(dialog);
  dialog.showModal();
  refresh();
}
export function showPdfAnnotationExport(app:Workbench,scope:'selected'|'pages'|'all'|{author:string;query:string},name:string,
  rows:Omit<AnnotationRow,'result'>[],signal:AbortSignal):Promise<boolean>{
  if(signal.aborted)return Promise.resolve(false);
  const local=(label:Caption)=>officeLabel(app,label);
  const dialog=element('dialog','pdf-scan-preview pdf-form-import pdf-annotation-export');
  const title=typeof scope==='object'
    ?local(['筛选作者 '+scope.author+' 的完整讨论（含其他作者回复及状态）','Threads for '+scope.author+' including replies and states by other authors'])
      +(scope.query?' · '+scope.query:'')
    :local(scope==='selected'?['所选批注与必要的上级批注','Selected annotations and their parents']
    :scope==='pages'?['所选页面的批注','Annotations on selected pages']:['全部批注','All annotations']);
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local(['取消','Cancel']),()=>dialog.close(),'x'));
  const body=element('div','pdf-form-import-content');
  const replies=rows.filter(row=>row.reply).length;
  const summary=element('p','',name+' · '+local([rows.length+' 条批注，含 '+replies+' 条回复',
    rows.length+' annotations including '+replies+' replies']));
  const table=element('table');
  const head=table.createTHead().insertRow();
  for(const label of [['页','Page'],['批注','Annotation'],['作者','Author'],['回复到','Reply to']] as const){
    const cell=element('th','',local(label));cell.scope='col';head.append(cell);
  }
  const content=table.createTBody();
  for(const item of rows){
    const row=content.insertRow();
    for(const value of [String(item.page),item.name||item.subtype,item.author||'—',item.reply||'—'])row.insertCell().textContent=value;
  }
  body.append(summary,table);
  const footer=element('footer','pdf-clean-copy-footer');
  footer.append(textButton(local(['下载批注 XFDF','Download XFDF']),()=>dialog.close('save'),'download','primary-button'));
  dialog.append(header,body,footer);
  return new Promise(resolve=>{
    const cancel=()=>dialog.close();
    signal.addEventListener('abort',cancel,{once:true});
    dialog.addEventListener('close',()=>{
      signal.removeEventListener('abort',cancel);
      dialog.remove();
      resolve(!signal.aborted&&dialog.returnValue==='save');
    },{once:true});
    document.body.append(dialog);
    dialog.showModal();
  });
}
