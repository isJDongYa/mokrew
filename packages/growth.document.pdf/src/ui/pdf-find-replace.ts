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
import { itemAt, finite, isList, isObject, numbers } from '@mokrew/contracts/field-values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type PdfReplacementMatch = {page:number; text:string; start:number; end:number; target?:Fields; notice?:string};

export function openPdfFindReplace(app:Workbench, initial:string, signal:AbortSignal, options:{
  active?:number;
  find:(query:string,signal:AbortSignal)=>Promise<{revision:number;matches:PdfReplacementMatch[];truncated:boolean}>;
  preview:(revision:number,commands:Fields[],signal:AbortSignal)=>Promise<Fields>;
  apply:(revision:number,commands:Fields[],current?:{match:PdfReplacementMatch;after:string})=>Promise<void>;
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
  const flowLabel=local('替换排版','Text flow');
  const flow=element('select');
  flow.setAttribute('aria-label',flowLabel);
  flow.append(new Option(local('行内续排','Reflow inline'),'inline'),
    new Option(local('原位替换','Keep adjacent text in place'),'preserve-position'));
  form.append(field(queryLabel,query),field(replacementLabel,replacement),field(flowLabel,flow),review);
  const results=element('div','pdf-find-replace-results');
  const status=element('p','muted');
  status.setAttribute('role','status');
  const footer=element('footer','pdf-clean-copy-footer');
  const impact=element('output','pdf-replacement-impact muted');
  impact.setAttribute('aria-live','polite');
  const details=element('details','pdf-replacement-glyphs');
  const summary=element('summary','',local('查看逐字变化','Review glyph changes'));
  const listing=element('ol');
  details.append(summary,listing);
  let pending:AbortController|undefined;
  let measuring:Promise<boolean>|undefined;
  let applying=false;
  function selectedEdits() {
    const selected=rows.filter(({box})=>box.checked && !box.disabled).map(({match})=>match);
    const grouped=new Map<string,PdfReplacementMatch[]>();
    for(const match of selected) {
      const key=JSON.stringify([match.page,match.target]);
      const group=grouped.get(key) ?? [];
      group.push(match);
      grouped.set(key,group);
    }
    return [...grouped.values()].map(group=>{
      const {page,target}=itemAt(group, 0);
      return {operation:'replaceText',pageNumber:page,target,flow:flow.value,
        replacements:group.map(({start,end})=>({start,end,text:replacement.value}))};
    });
  }
  function currentMatch(){
    if(options.active===undefined||query.value.trim()!==initial.trim())return;
    const row=rows[options.active];
    if(row?.box.checked&&!row.box.disabled&&rows.every(other=>other===row||!other.box.checked))
      return {match:row.match,after:replacement.value};
    return undefined;
  }
  const apply=textButton(local('替换已确认项目','Replace confirmed occurrences'),()=>app.act(async()=>{
    if (!plan || apply.disabled || applying) return;
    const check=measuring,revision=plan.revision;
    if (!check || !await check || check!==measuring || !plan || revision!==plan.revision || applying) return;
    applying=true;
    apply.disabled=true;
    try { await options.apply(revision,selectedEdits(),currentMatch()); dialog.close(); }
    catch (error) {
      applying=false;
      apply.disabled=false;
      status.textContent=error instanceof Error ? error.message : String(error);
    }
  }),'replace','primary-button');
  footer.append(status,apply);
  dialog.append(header,form,results,impact,details,footer);

  const lifetime=new AbortController();
  let running:AbortController|undefined;
  let plan:Awaited<ReturnType<typeof options.find>>|undefined;
  let rows:{box:HTMLInputElement;match:PdfReplacementMatch}[]=[];
  function update():void {
    pending?.abort();measuring=undefined;
    impact.textContent='';
    impact.hidden=true;
    details.hidden=true;
    listing.replaceChildren();
    apply.disabled=applying || !plan || !rows.some(({box})=>box.checked && !box.disabled);
    if(plan) {
      const usable=rows.filter(({box})=>!box.disabled);
      status.textContent=usable.filter(({box})=>box.checked).length+' / '+usable.length+' '+local('项已确认','confirmed');
      if(currentMatch())status.textContent+=' · '+local('替换后定位下一项','Move to the next match after replacing');
      const restricted=rows.length-usable.length;
      if (restricted) status.textContent+=' · '+restricted+' '+local('项只读或为识别文字','read-only or recognized matches');
      if(plan.truncated) status.textContent+=' · '+local('仅显示前 200 项','Showing the first 200');
      if (apply.disabled) return;
      const controller=pending=new AbortController();
      const cancel=AbortSignal.any([controller.signal,lifetime.signal,signal]);
      impact.dataset.state='pending';
      impact.hidden=false;
      impact.textContent=local('正在核对字形和相邻内容…','Checking glyph placement…');
      measuring=options.preview(plan.revision,selectedEdits(),cancel).then(result=>{
        if (cancel.aborted) return false;
        const moved=Number(result.displaced),shift=Number(Number(result.maxShift).toFixed(3));
        impact.dataset.state='ready';
        const describe=(record:unknown)=>{
          if(!isObject(record)||typeof record.font!=='string'||typeof record.text!=='string'||!numbers(record.origin))return '∅';
          const {font,text,origin}=record;
          const label=text===' '?local('空格','space'):text;
          return label+' · '+font+' ('+origin.map(n=>Number(n.toFixed(2))).join(', ')+')';
        };
        for(const value of (isList(result.changes)?result.changes:[])) {
          if(!isObject(value)||!finite(value.page))continue;
          listing.append(element('li','',local('第 '+value.page+' 页','Page '+value.page)+' · '+
            describe(value.before)+' → '+describe(value.after)));
        }
        if(result.truncated) listing.append(element('li','',local('仅显示前 1024 个变化','Showing the first 1,024 changes')));
        details.hidden=!listing.childElementCount;
        impact.textContent=local('涉及 '+result.affected+' 个字形，移位 '+moved+' 个，最大位移 '+shift+
          ' pt，替换字体 '+result.substitutions+' 个。',result.affected+' glyphs affected, '+moved+
          ' moved, maximum displacement '+shift+' pt, '+result.substitutions+' font changes.');
        return true;
      }).catch((error:unknown)=>{
        if (cancel.aborted) return false;
        impact.dataset.state='blocked';
        impact.textContent='';
        status.textContent=error instanceof Error ? error.message : String(error);
        return false;
      });
    }
  }
  flow.addEventListener('change',update);
  query.addEventListener('input',()=>{
    running?.abort(); plan=undefined; rows=[]; results.replaceChildren(); status.textContent=''; update();
  });
  const replacementValue=()=>replacement.value ? replacementLabel+' · '+replacement.value : local('删除此范围','Remove this range');
  const updateReplacement=()=>{
    update();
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
        if(index===options.active && query.value.trim()===initial.trim()) {
          row.setAttribute('aria-current','true');
          excerpt.prepend(element('strong','',local('当前命中 · ','Current match · ')));
        }
        row.dataset.page=String(match.page);
        row.append(box,element('span','muted',local('第 '+match.page+' 页','Page '+match.page)),excerpt);
        results.append(row);
        rows.push({box,match});
      }
      update();
      results.querySelector('[aria-current]')?.scrollIntoView({block:'nearest'});
      if(!rows.length) status.textContent=local('没有匹配项','No matches');
    });
  });
  const close=()=>{ lifetime.abort(); dialog.remove(); };
  dialog.addEventListener('close',()=>{ signal.removeEventListener('abort',close); close() },{once:true});
  signal.addEventListener('abort',close,{once:true});
  update();
  document.body.append(dialog);
  dialog.showModal();
  if(options.active!==undefined && initial.trim()) form.requestSubmit();
  query.focus();
}
