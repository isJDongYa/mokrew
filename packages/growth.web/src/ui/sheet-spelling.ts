import { button, element, field, input } from './dom.js';
import { officeLabel, type Caption } from './office-ribbon.js';
import type { Workbench } from './web.js';

export type SpellingPage = { id:string; revision:number; cells:SpellingCell[]; next?:number };
type SpellingCell = { noteId?:string;author?:string;commentId?:string; cell:string; text:string; writable:boolean };
type Word = { word:string; start:number };
type Issue = SpellingCell & Word & { suggestions:string[] };
type Correction = { noteId?:string;author?:string;commentId?:string; id:string; revision:number; cell:string; text:string };
const validWord=/^\p{L}[\p{L}\p{M}\p{N}'’\-]*$/u;

export function openSheetSpelling(app:Workbench,anchor:HTMLElement,ranges:readonly string[],
  read:(after:number,signal:AbortSignal)=>Promise<SpellingPage>,write:(correction:Correction)=>Promise<boolean>,
  locate:(cell:string)=>void):void {
  const check=window.mokrew?.checkSpelling;
  if (!check) return;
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
  const dictionaryKey='mokrew.sheet.localDictionary';
  const words=new Set<string>();
  try{
    const stored:unknown=JSON.parse(localStorage.getItem(dictionaryKey)??'[]');
    if(Array.isArray(stored))for(const value of stored)if(typeof value==='string'&&validWord.test(value))words.add(value);
  }catch{ /* Use a session dictionary if persistence is unavailable. */ }
  const manage=element('details','sheet-personal-dictionary');
  const vocabulary=element('select');
  vocabulary.setAttribute('aria-label',label(['本地词库','Local dictionary']));
  vocabulary.size=4;
  const custom=input(label(['新词','New word']));
  custom.maxLength=128;
  const refreshWords=()=>{
    vocabulary.replaceChildren(...[...words].sort().map(w=>new Option(w,w)));
    try{localStorage.setItem(dictionaryKey,JSON.stringify([...words]))}catch{}
  };
  function addWord(w:string){
    if(!validWord.test(w)||w.length>128||writing)return;
    words.add(w);custom.value='';refreshWords();app.act(scan);
  }
  refreshWords();
  manage.append(element('summary','',label(['本地词库','Local dictionary'])),vocabulary,custom,
    button(label(['添加新词','Add word']),()=>addWord(custom.value.trim())),
    button(label(['删除选中词','Remove selected word']),()=>{if(words.delete(vocabulary.value)){refreshWords();app.act(scan)}}));
  actions.append(close,search);
  form.append(manage);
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
  app.popups.open(new DOMRect(Math.max(8,innerWidth-530),rect.bottom,0,0),panel,true,false,'bottom',()=>pending?.abort());
  locale.addEventListener('input',()=>{
    if (writing) return;
    pending?.abort();
    pending=active=undefined;
    status.textContent='';
    clearReport();
    search.disabled=false;
    skipped.clear();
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
      let after=0;
      do {
        const page=await read(after,request.signal);
        request.signal.throwIfAborted();
        if (active && (active.id!==page.id || active.revision!==page.revision)) throw Error(label(
          ['工作簿已更改，请重新检查选区。','The workbook changed. Check the selection again.']));
        active=page;
        scopedCells+=page.cells.length;
        const wordLists=page.cells.map(cell=>Array.from(segmenter.segment(cell.text)).flatMap(({isWordLike,segment,index:start})=>
          isWordLike && segment.length<=128 && validWord.test(segment) ? [{word:segment,start}] : []));
        const unknown=[...new Set(wordLists.flatMap(words=>words.flatMap(({word})=>dictionary.has(word) ? [] : [word])))];
        // Only distinct local tokens travel to the host dictionary. Cell text and addresses stay in the editor.
        for (let offset=0;offset<unknown.length;offset+=64) {
          request.signal.throwIfAborted();
          const batch=unknown.slice(offset,offset+64);
          const findings=new Map((await check!(batch,canonical ?? '')).map(item=>[item.word,item.suggestions]));
          for (const word of batch) dictionary.set(word,findings.get(word) ?? null);
        }
        page.cells.forEach((cell,row)=>{
          for (const token of wordLists[row] ?? []) {
            const suggestions=dictionary.get(token.word);
            if (!suggestions) continue;
            const item={...cell,...token,suggestions};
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
    if (!item) return;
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
    const ignore=button(label(['忽略此处','Ignore once']),()=>{
      skipped.add(issueKey(item));
      issues.splice(index,1);
      index=Math.max(0,Math.min(index,issues.length-1));
      show();
    },undefined,'flat-button');
    const apply=button(label(['应用更正','Apply correction']),()=>app.act(()=>correct(item,replacement.value)),undefined,'primary-button');
    const eligibility=()=>{apply.disabled=!item.writable || !replacement.value.trim() || replacement.value===item.word};
    replacement.addEventListener('input',eligibility);
    eligibility();
    controls.append(previous,next,ignore,
      button(label(['加入词库','Add to dictionary']),()=>addWord(item.word),undefined,'flat-button'),apply);
    report.append(location,excerpt,choices,field(replacementLabel,replacement),controls);
  }
  async function correct(item:Issue,value:string):Promise<void> {
    if (!active || writing || !item.writable || !value.trim() || value===item.word) return;
    const result=item.text.slice(0,item.start)+value+item.text.slice(item.start+item.word.length);
    if (result.length>32_767 || /[\u0000-\u001f\u007f]/u.test(value)) {
      status.textContent=label(['请输入有效的更正文字。','Enter valid replacement text.']);
      return;
    }
    writing=true;
    const controls=[...panel.querySelectorAll<HTMLInputElement|HTMLButtonElement>('input,button')].filter(control=>!control.disabled);
    for (const control of controls) control.disabled=true;
    panel.setAttribute('aria-busy','true');
    let applied=false;
    try {
      applied=await write({id:active.id,revision:active.revision,cell:item.cell,text:result,noteId:item.noteId,author:item.author,commentId:item.commentId});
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
