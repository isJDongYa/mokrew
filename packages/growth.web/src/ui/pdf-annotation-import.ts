import { button, element, field, input, textButton } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Caption } from './office-ribbon.js';
import type { Workbench } from './web.js';

type AnnotationRow={page:number;name?:string;author?:string;subtype:string;reply?:string;result:'add'|'update'|'conflict'};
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
      for(const value of [String(row.page),row.name || row.subtype,row.author || '—',row.reply || '—',local(captions[row.result])]) {
        item.append(element('td','',value));
      }
      return item;
    }));
    const count=result.rows.filter(row=>selected?.has(row.page)).length;
    status.textContent=local([count+' 条批注待导入',count+' annotations selected'])+(result.error?' · '+result.error:'');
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
