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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { proofOptions, readProofing, validWord } from './sheet-proof-tools.js';
import { spellingRichValue, type SpellingRun } from './sheet-spelling-runs.js';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type SpellingPage = { id:string; revision:number; cells:SpellingCell[]; next?:number };
type SpellingCell = { runs?:SpellingRun[]; noteId?:string;author?:string;commentId?:string; cell:string; text:string; writable:boolean };
type Word = { word:string; start:number };
type Issue = SpellingCell & Word & { suggestions:string[] };
type Correction = Pick<SpellingCell,'cell'|'noteId'|'author'|'commentId'|'text'> & {value?:ReturnType<typeof spellingRichValue>};

export function openSheetSpelling(app:Workbench,anchor:HTMLElement,ranges:readonly string[],
  read:(after:number,signal:AbortSignal,all:boolean)=>Promise<SpellingPage>,
  write:(version:SpellingPage,corrections:Correction[])=>Promise<boolean>,
  locate:(cell:string)=>void):void {
  const hostCheck=window.mokrew?.checkSpelling;
  if (!hostCheck) return;
  const check=hostCheck;
  const label=(caption:Caption)=>officeLabel(app,caption);
  const title=label(['拼写检查','Spelling']);
  const panel=element('div','menu form-popover sheet-spelling');
  panel.setAttribute('role','dialog');
  panel.setAttribute('aria-label',title);
  const header=element('header','sheet-find-title',title);
  const rangeLabel=element('small','muted',ranges.join(', '));
  rangeLabel.title=ranges.join(', ');
  header.append(rangeLabel);
  const form=element('form','sheet-spelling-form');
  const localeLabel=label(['词典语言','Dictionary language']);
  const locale=input(localeLabel);
  locale.placeholder=label(['系统默认','System default']);
  locale.maxLength=35;
  locale.spellcheck=false;
  if (window.mokrew?.spellingLanguageOverride) form.append(field(localeLabel,locale));
  const status=element('output','sheet-spelling-status');
  status.setAttribute('aria-live','polite');
  const report=element('div','sheet-spelling-report');
  const actions=element('footer','sheet-data-actions');
  const close=button(label(['关闭','Close']),()=>app.popups.close(true),undefined,'flat-button');
  const search=button(label(['检查选区','Check selection']),()=>app.act(scan),undefined,'primary-button');
  const settings=readProofing();
  const {accepted:words,replacements,preferences}=settings;
  if(window.mokrew?.spellingLanguageOverride)locale.value=preferences.locale;
  let entire=ranges.length===1&&ranges[0]==='A1:XFD1048576';
  const options=element('details','sheet-proof-settings');
  options.append(element('summary','',label(['选项','Options'])),proofOptions(app,settings,()=>app.act(scan)));
  const ignored=new Set<string>();
  const manage=element('details','sheet-personal-dictionary');
  const vocabulary=element('select');
  vocabulary.setAttribute('aria-label',label(['本地词库','Local dictionary']));
  vocabulary.size=4;
  const custom=input(label(['新词','New word']));
  custom.maxLength=128;
  const refreshWords=()=>{
    vocabulary.replaceChildren(...[...words].sort().map(w=>new Option(w,w)));
    settings.save();
  };
  function addWord(w:string){
    if(!validWord.test(w)||w.length>128||writing)return;
    replacements.delete(w);words.add(w);custom.value='';refreshWords();app.act(scan);
  }
  vocabulary.replaceChildren(...[...words].sort().map(w=>new Option(w,w)));
  manage.append(element('summary','',label(['本地词库','Local dictionary'])),vocabulary,custom,
    button(label(['添加新词','Add word']),()=>addWord(custom.value.trim())),
    button(label(['删除选中词','Remove selected word']),()=>{if(words.delete(vocabulary.value)){refreshWords();app.act(scan)}}));
  const cancel=button(label(['取消','Cancel']),()=>app.popups.close(true),undefined,'flat-button');
  actions.append(cancel,close,search);
  const extra=element('div','sheet-proof-extra');
  extra.append(manage,options);
  form.append(extra);
  form.append(status,report,actions);
  panel.append(header,form);
  let pending:AbortController|undefined;
  let active:SpellingPage|undefined;
  let issues:Issue[]=[];
  let index=0;
  let scopedCells=0;
  let writing=false;
  const skipped=new Set<string>();
  const issueKey=(item:Issue)=>JSON.stringify([item.cell,item.noteId,item.commentId,item.start,item.word]);
  const rect=anchor.getBoundingClientRect();
  app.popups.open(new DOMRect(Math.max(8,innerWidth/2-299),rect.bottom,0,0),panel,true,false,'bottom',()=>pending?.abort());
  locale.addEventListener('input',()=>{
    if (writing) return;
    pending?.abort();
    pending=active=undefined;
    status.textContent='';
    clearReport();
    search.disabled=false;
    skipped.clear();ignored.clear();
    panel.removeAttribute('aria-busy');
  });
  form.addEventListener('submit',event=>{event.preventDefault();app.act(scan)});
  app.act(scan);

  function clearReport():void {
    issues=[];
    index=0;
    scopedCells=0;
    report.replaceChildren();
    delete status.dataset.spellingStatus;
  }
  async function scan():Promise<void> {
    if (writing) return;
    pending?.abort();
    const request=new AbortController();
    pending=request;
    active=undefined;
    clearReport();
    search.disabled=true;
    panel.setAttribute('aria-busy','true');
    status.textContent=label(['正在检查选区…','Checking the selection…']);
    try {
      const lang=locale.value.trim();
      const canonical=lang ? Intl.getCanonicalLocales(lang)[0] : undefined;
      const segmenter=new Intl.Segmenter(canonical,{granularity:'word'});
      const dictionary=new Map<string,string[]|null>([...words].map(word=>[word,null]));
      for(const [word,replacement] of replacements)dictionary.set(word,[replacement]);
      for(const word of ignored)dictionary.set(word,null);
      let after=0;
      do {
        const page=await read(after,request.signal,entire);
        request.signal.throwIfAborted();
        if (active && (active.id!==page.id || active.revision!==page.revision)) throw Error(label(
          ['工作簿已更改，请重新检查选区。','The workbook changed. Check the selection again.']));
        active=page;
        scopedCells+=page.cells.length;
        const wordLists=page.cells.map(cell=>Array.from(segmenter.segment(cell.text)).flatMap(({isWordLike,segment,index:start})=>
          isWordLike && segment.length<=128 && validWord.test(segment)
          && (replacements.has(segment)||(!(preferences.skipCaps && /\p{Lu}/u.test(segment) && segment===segment.toUpperCase())
            && !(preferences.skipNumbers && /\p{N}/u.test(segment)))) ? [{word:segment,start}] : []));
        const unknown=[...new Set(wordLists.flatMap(words=>words.flatMap(({word})=>dictionary.has(word) ? [] : [word])))];
        // Only distinct local tokens travel to the host dictionary. Cell text and addresses stay in the editor.
        for (let offset=0;offset<unknown.length;offset+=64) {
          request.signal.throwIfAborted();
          const batch=unknown.slice(offset,offset+64);
          const findings=new Map((await check(batch,canonical ?? '')).map(item=>[item.word,item.suggestions]));
          for (const word of batch) dictionary.set(word,findings.get(word) ?? null);
        }
        page.cells.forEach((cell,row)=>{
          for (const token of wordLists[row] ?? []) {
            const suggestions=dictionary.get(token.word);
            if (!suggestions) continue;
            const item={...cell,...token,suggestions:preferences.suggest?suggestions:[]};
            if (!skipped.has(issueKey(item))) issues.push(item);
          }
        });
        if (page.next!==undefined && page.next<=after) throw new Error('The spelling cursor did not advance');
        after=page.next ?? 0;
      } while (after);
      request.signal.throwIfAborted();
      if (!panel.isConnected) return;
      show();
    } catch(error) {
      if (!request.signal.aborted) {
        active=undefined;
        clearReport();
        status.textContent=error instanceof Error ? error.message : String(error);
        status.dataset.spellingStatus='error';
      }
    } finally {
      if (!request.signal.aborted) {
        pending=undefined;
        search.disabled=false;
        panel.removeAttribute('aria-busy');
      }
    }
  }
  function show():void {
    report.replaceChildren();
    const item=issues[index];
    const count=label([`${scopedCells} 处文本`,`${scopedCells} text entries`]);
    status.dataset.spellingStatus=item ? 'findings' : 'complete';
    status.textContent=item ? label([`${count} · ${issues.length} 处拼写提示`,`${count} · ${issues.length} spelling findings`])
      : label([`${count} · 检查完成`,`${count} · Checked`]);
    if (!item) {
      if(!entire){
        const more=element('div','sheet-data-actions');
        more.append(element('span','',label(['是否继续检查整张工作表？','Continue checking the entire sheet?'])),
          button(label(['否','No']),()=>more.remove()),button(label(['是','Yes']),()=>{
            entire=true;
            rangeLabel.textContent=rangeLabel.title='A1:XFD1048576';
            app.act(scan);
          },undefined,'primary-button'));
        report.append(more);
      }
      return;
    }
    locate(item.cell);
    const location=element('div','sheet-spelling-location');
    const reference=button(item.cell,()=>locate(item.cell),undefined,'flat-button');
    const word=element('strong','',item.word);
    word.dataset.spellingWord=item.word;
    location.append(reference,item.commentId?label(['批注','Comment']):item.noteId?label(['备注','Note']):'',word,element('small','muted',`${index+1} / ${issues.length}`));
    const excerpt=element('p','sheet-spelling-excerpt');
    const snippetStart=Math.max(0,item.start-72);
    const fromEnd=item.start+item.word.length;
    const snippetEnd=Math.min(item.text.length,fromEnd+72);
    excerpt.append((snippetStart?'…':'')+item.text.slice(snippetStart,item.start),element('mark','',item.word),
      item.text.slice(fromEnd,snippetEnd)+(snippetEnd<item.text.length?'…':''));
    const replacementLabel=label(['更正为','Replace with']);
    const replacement=input(replacementLabel,item.suggestions[0] ?? '');
    replacement.spellcheck=false;
    replacement.maxLength=128;
    replacement.disabled=!item.writable;
    const choices=element('div','sheet-spelling-choices');
    for (const choice of item.suggestions.slice(0,8)) {
      const control=button(choice,()=>{replacement.value=choice;replacement.dispatchEvent(new Event('input'))},undefined,'flat-button');
      control.dataset.spellingSuggestion=choice;
      control.disabled=!item.writable;
      choices.append(control);
    }
    if (!item.writable) choices.append(element('small','muted',label(['受保护的单元格','Protected cell'])));
    const controls=element('div','sheet-spelling-controls');
    const previous=button(label(['上一处','Previous finding']),()=>{index--;show()},'chevron-left');
    previous.disabled=index===0;
    const next=button(label(['下一处','Next finding']),()=>{index++;show()},'chevron-right');
    next.disabled=index>=issues.length-1;
    const ignore=button(label(['忽略','Ignore once']),()=>{
      skipped.add(issueKey(item));
      issues.splice(index,1);
      index=Math.max(0,Math.min(index,issues.length-1));
      show();
    },undefined,'flat-button');
    const ignoreAll=button(label(['全部忽略','Ignore all']),()=>{
      ignored.add(item.word);
      issues=issues.filter(issue=>issue.word!==item.word);
      index=0;
      show();
    },undefined,'flat-button');
    const apply=button(label(['应用更正','Apply correction']),()=>app.act(()=>correct(item,replacement.value,false)),undefined,'primary-button');
    const changeAll=button(label(['全部更改','Change all']),()=>app.act(()=>correct(item,replacement.value,true)),undefined,'flat-button');
    const eligibility=()=>{apply.disabled=changeAll.disabled=!item.writable || !replacement.value.trim() || replacement.value===item.word};
    replacement.addEventListener('input',eligibility);
    eligibility();
    controls.append(apply,changeAll,ignore,ignoreAll,
      button(label(['加入词库','Add to dictionary']),()=>addWord(item.word),undefined,'flat-button'));
    location.append(previous,next);
    const suggestions=element('div','sheet-spelling-suggestions');
    suggestions.append(field(replacementLabel,replacement),element('small','muted',label(['更正建议','Suggestions'])),choices);
    report.append(location,excerpt,suggestions,controls);
  }
  async function correct(item:Issue,value:string,all:boolean):Promise<void> {
    if (!active || writing || !item.writable || !value.trim() || value===item.word) return;
    const groups=new Map<string,Issue[]>();
    for(const issue of all?issues:[item]){
      if(issue.word!==item.word||!issue.writable)continue;
      const key=JSON.stringify([issue.cell,issue.noteId,issue.commentId]);
      const group=groups.get(key)??[];
      group.push(issue);
      groups.set(key,group);
    }
    const corrections:Correction[]=[];
    for(const group of groups.values()){
      const first=itemAt(group, 0);
      const edits=group.map(({start,word})=>({start,word,replacement:value}));
      let result=first.text;
      for(const {start,word} of edits.slice().reverse())result=result.slice(0,start)+value+result.slice(start+word.length);
      if (result.length>32_767 || /[\u0000-\u001f\u007f]/u.test(value)) {
        status.textContent=label(['请输入有效的更正文字。','Enter valid replacement text.']);
        return;
      }
      corrections.push(omitUndefined({cell:first.cell,text:result,noteId:first.noteId,author:first.author,commentId:first.commentId,
        value:first.runs?spellingRichValue(first.runs,edits):undefined}));
    }
    writing=true;
    const controls=[...panel.querySelectorAll<HTMLInputElement|HTMLButtonElement>('input,button')].filter(control=>!control.disabled);
    for (const control of controls) control.disabled=true;
    panel.setAttribute('aria-busy','true');
    let applied=false;
    try {
      applied=await write(active,corrections);
      if (!applied) status.textContent=label(['未写入单元格。','The cell was not changed.']);
    } catch(error) {
      active=undefined;
      clearReport();
      status.textContent=error instanceof Error ? error.message : String(error);
      status.dataset.spellingStatus='error';
    } finally {
      writing=false;
      for (const control of controls) control.disabled=false;
      panel.removeAttribute('aria-busy');
    }
    if (applied && panel.isConnected) await scan();
  }
}
