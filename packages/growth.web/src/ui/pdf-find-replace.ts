import { button, element, field, input, textButton } from './dom.js';
import { officeLabel } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export type PdfReplacementMatch = {page:number; text:string; start:number; end:number; target?:Fields; notice?:string};

export function openPdfFindReplace(app:Workbench, initial:string, signal:AbortSignal, options:{
  find:(query:string,signal:AbortSignal)=>Promise<{revision:number;matches:PdfReplacementMatch[];truncated:boolean}>;
  apply:(revision:number,commands:Fields[])=>Promise<void>;
}):void {
  if (signal.aborted) return;
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const title=local('查找和替换原生文字','Find and replace native text');
  const dialog=element('dialog','pdf-scan-preview pdf-find-replace');
  dialog.setAttribute('aria-label',title);
  const header=element('header');
  header.append(element('strong','',title),button(local('关闭','Close'),()=>dialog.close(),'x'));
  const form=element('form','pdf-find-replace-controls');
  const queryLabel=local('查找文字','Find text'), replacementLabel=local('替换为','Replace with');
  const query=input(queryLabel,initial), replacement=input(replacementLabel,'');
  query.maxLength=512;
  replacement.maxLength=1024;
  const review=textButton(local('预览替换范围','Preview replacement ranges'),()=>form.requestSubmit(),'list-checks');
  form.append(field(queryLabel,query),field(replacementLabel,replacement),review);
  const results=element('div','pdf-find-replace-results');
  const status=element('p','muted');
  status.setAttribute('role','status');
  const footer=element('footer','pdf-clean-copy-footer');
  const apply=textButton(local('替换已确认项目','Replace confirmed occurrences'),()=>app.act(async()=>{
    if (!plan || apply.disabled) return;
    const selected=rows.filter(({box})=>box.checked && !box.disabled).map(({match})=>match);
    const grouped=new Map<string,PdfReplacementMatch[]>();
    for(const match of selected) {
      const key=JSON.stringify([match.page,match.target]);
      const group=grouped.get(key) ?? [];
      group.push(match);
      grouped.set(key,group);
    }
    const edits=[...grouped.values()].map(group=>{
      const {page,target}=group[0]!;
      return {operation:'replaceText',pageNumber:page,target,
        replacements:group.map(({start,end})=>({start,end,text:replacement.value}))};
    });
    apply.disabled=true;
    try { await options.apply(plan.revision,edits); dialog.close(); }
    catch (error) {
      apply.disabled=false;
      status.textContent=error instanceof Error ? error.message : String(error);
    }
  }),'replace','primary-button');
  footer.append(status,apply);
  dialog.append(header,form,results,footer);

  const lifetime=new AbortController();
  let running:AbortController|undefined;
  let plan:Awaited<ReturnType<typeof options.find>>|undefined;
  let rows:{box:HTMLInputElement;match:PdfReplacementMatch}[]=[];
  function update():void {
    apply.disabled=!plan || !rows.some(({box})=>box.checked && !box.disabled);
    if(plan) {
      const usable=rows.filter(({box})=>!box.disabled);
      status.textContent=usable.filter(({box})=>box.checked).length+' / '+usable.length+' '+local('项已确认','confirmed');
      const restricted=rows.length-usable.length;
      if (restricted) status.textContent+=' · '+restricted+' '+local('项只读或为识别文字','read-only or recognized matches');
      if(plan.truncated) status.textContent+=' · '+local('仅显示前 200 项','Showing the first 200');
    }
  }
  query.addEventListener('input',()=>{
    running?.abort(); plan=undefined; rows=[]; results.replaceChildren(); status.textContent=''; update();
  });
  const replacementValue=()=>replacement.value ? replacementLabel+' · '+replacement.value : local('删除此范围','Remove this range');
  const updateReplacement=()=>{
    results.querySelectorAll<HTMLElement>('[data-pdf-replacement-value]').forEach(preview=>{
      preview.textContent=replacementValue();
    });
  };
  replacement.addEventListener('input',updateReplacement);
  replacement.addEventListener('change',updateReplacement);
  form.addEventListener('submit',event=>{
    event.preventDefault();
    if (!query.value.trim()) return;
    running?.abort(); plan=undefined; rows=[]; results.replaceChildren(); update();
    const controller=new AbortController();
    running=controller;
    const cancel=AbortSignal.any([controller.signal,lifetime.signal,signal]);
    status.textContent=local('正在查找…','Finding text…');
    app.act(async()=>{
      const found=await options.find(query.value.trim(),cancel);
      if(cancel.aborted || running!==controller) return;
      plan=found;
      for(const [index,match] of found.matches.entries()) {
        const row=element('label','pdf-find-replace-match');
        const box=input('', '', 'checkbox');
        box.setAttribute('aria-label',local('确认第 '+(index+1)+' 项','Confirm match '+(index+1)));
        box.disabled=!match.target;
        box.addEventListener('change',update);
        const excerpt=element('span','pdf-find-replace-excerpt');
        excerpt.append(match.text.slice(Math.max(0,match.start-28),match.start),
          element('mark','',match.text.slice(match.start,match.end)),match.text.slice(match.end,match.end+36));
        if (match.target) {
          const value=element('span','muted pdf-find-replace-detail',replacementValue());
          value.dataset.pdfReplacementValue='';
          excerpt.append(value);
        } else if (match.notice) {
          const reason=element('span','muted pdf-find-replace-detail',match.notice);
          reason.id='pdf-replacement-notice-'+crypto.randomUUID();
          box.setAttribute('aria-describedby',reason.id);
          excerpt.append(reason);
        }
        row.dataset.page=String(match.page);
        row.append(box,element('span','muted',local('第 '+match.page+' 页','Page '+match.page)),excerpt);
        results.append(row);
        rows.push({box,match});
      }
      update();
      if(!rows.length) status.textContent=local('没有匹配项','No matches');
    });
  });
  const close=()=>{ lifetime.abort(); dialog.remove(); };
  dialog.addEventListener('close',()=>{ signal.removeEventListener('abort',close); close() },{once:true});
  signal.addEventListener('abort',close,{once:true});
  update();
  document.body.append(dialog);
  dialog.showModal();
  query.focus();
}
