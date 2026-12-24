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
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { WordTools } from './word-tools.js';
import type { WordWorkbench, WordSelection } from './word-workbench.js';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { optionalField, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { changes } from './word-settings.js';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';

type Destination = { label: string; href?: string; paragraph?: Fields };
type Target = { paragraph: Fields; start: number; end: number; picture?: Fields };

// Document and target are supplied by the same local path picker. Encode each
// component separately so that spaces, '#' and '?' remain part of the name.
export function relativeFileLink(source: string, target: string): string | undefined {
  const split=(path:string)=>path.split(/[/\\]/u);
  const base=split(source),file=split(target);
  base.pop();
  if (!file.at(-1) || base[0]!==file[0]) return;
  let common=0;
  while (common<base.length && common<file.length-1 && base[common]===file[common]) common++;
  if (!common) return;
  return ('../'.repeat(base.length-common)||'./')+file.slice(common).map(encodeURIComponent).join('/');
}

// Split at the two text boundaries only. Linking a selection keeps the original
// run properties, including style references and the separate script fonts.
function linkedRuns(runs: Fields[], from: number, to: number, value: string, href: string, tip: string, history?:boolean) {
  const original = runs.map(r => stringValue(r.text)).join('');
  const slice = (start: number, end: number) => {
    let at = 0;
    return runs.flatMap(run => {
      const text = stringValue(run.text);
      const a = Math.max(0, start - at), b = Math.min(text.length, end - at);
      at += text.length;
      return a < b ? [{ ...run, text: text.slice(a,b) }] : [];
    });
  };
  const selected = slice(from, to);
  const base = selected[0] ?? slice(Math.max(0,from-1), from || 1)[0] ?? {};
  const middle:(Fields & {text:string})[] = value === original.slice(from,to) ? selected : [{ ...base, text: value }];
  return [...slice(0,from), ...middle.map(({text,href:_href,linkTip:_tip,linkHistory:_history,...style}) => ({
    ...style, text, ...(href?{href}:{}), ...(tip && href ? {linkTip:tip} : {}), ...(href && history!==undefined ? {linkHistory:history} : {}),
  })), ...slice(to,original.length)];
}

export function openWordLink(tools: WordTools, owner: HTMLElement, word: Fields,
  target: Target, release?: (()=>void)&{ isCurrent?:()=>boolean; selectLink?:(id:string,start:number,end:number)=>void },
  location?:{path?:string;workspace?:string}): void {
  const {paragraph,picture} = target;
  const link=object(picture?.pictureLink);
  let {start,end}=target;
  const spans:{href:string;tip:string;history?:boolean;start:number;end:number}[]=[];
  let offset=0;
  for(const run of picture?[]:records(paragraph.runs)) {
    const from=offset;
    offset+=stringValue(run.text).length;
    const href=stringValue(run.href),tip=stringValue(run.linkTip);
    if(!href)continue;
    const history=typeof run.linkHistory==='boolean'?run.linkHistory:undefined;
    const last=spans.at(-1);
    if(last && last.end===from && last.href===href && last.tip===tip && last.history===history)last.end=offset;
    else spans.push({href,tip,...optionalField('history', history),start:from,end:offset});
  }
  const editing=picture ? (link.href ? {href:stringValue(link.href),tip:stringValue(link.tip),
    history:typeof link.history==='boolean'?link.history:undefined,start:0,end:0} : undefined) : spans.find(s=>start>=s.start && end<=s.end && start<s.end);
  if(editing){start=editing.start;end=editing.end}
  const selected = picture ? stringValue(picture.name||picture.alt||picture.drawingId) : stringValue(paragraph.text).slice(start,end);
  const label = (c:Caption) => tools.label(c);
  const title = label(editing?['编辑超链接','Edit hyperlink']:['插入超链接','Insert hyperlink']);
  const dialog = element('dialog','word-settings word-link-dialog');
  dialog.setAttribute('aria-label',title);
  const form = element('form');
  const main = element('div','word-link-layout');
  const modes = element('div','word-link-modes');
  const pane = element('div','word-link-target');
  const name = input(label(picture?['图片','Picture']:['要显示的文字','Text to display']),selected);
  name.readOnly=!!picture;
  const tip = input(label(['屏幕提示','ScreenTip']));
  const showTip = button(label(['屏幕提示…','ScreenTip…']),()=>{
    tip.hidden = !tip.hidden;
    showTip.setAttribute('aria-expanded',String(!tip.hidden));
    if (!tip.hidden) tip.focus();
  });
  tip.hidden = true;
  tip.maxLength = 255;
  showTip.setAttribute('aria-expanded','false');
  const head = element('div','word-link-name');
  head.append(field(name.placeholder,name), showTip);
  const url = input(label(['网址','URL']));
  const mail = input(label(['电子邮件地址','Email address']),'','email');
  const subject = input(label(['主题','Subject']));
  const destinations = element('select');
  destinations.size = 8;
  destinations.setAttribute('aria-label', label(['请选择文档中的位置','Choose a place in this document']));
  const options:Destination[] = [];
  const blocks = new Map(records(word.blocks).filter(p=>p.type==='paragraph').map(p=>[p.id,p]));
  const add = (parent:HTMLElement, item: Destination) => {
    parent.append(new Option(item.label,String(options.length)));
    options.push(item);
  };
  const top = blocks.values().next().value;
  if (top) add(destinations, {label:label(['文档顶端','Top of document']),paragraph:top});
  const headings=element('optgroup'), bookmarks=element('optgroup');
  headings.label=label(['标题','Headings']);
  bookmarks.label=label(['书签','Bookmarks']);
  for (const heading of records(word.outline)) {
    const p=blocks.get(heading.paragraphId);
    if (p) add(headings,{label:stringValue(heading.text),paragraph:p});
  }
  for (const b of records(word.bookmarks)) {
    if (b.shadowedBy !== undefined || !b.endParagraphId || b.columnIssue === "empty") continue;
    const text=stringValue(b.name);
    if (text) add(bookmarks,{label:text,href:'#'+text});
  }
  destinations.append(headings,bookmarks);
  destinations.selectedIndex=-1;
  const footer = element('div','word-settings-footer');
  const error = element('div','word-settings-error');
  error.setAttribute('role','alert');
  const cancel=button(label(['取消','Cancel']),()=>dialog.close());
  const ok=button(label(['确定','OK']),()=>{},undefined,'primary-button');
  ok.type='submit';
  const remove=button(label(['删除链接','Remove link']),()=>commit('',true));
  if(editing)footer.append(remove);
  footer.append(cancel,ok);
  let manual=!!selected, mode=0, sending=false, acceptedEnd:number|undefined;
  const destination=()=>options[destinations.selectedIndex];
  const address=()=> mode===0 ? url.value.trim() : mode===1 ? destination()?.label ?? ''
    : mail.value.trim() ? 'mailto:'+mail.value.trim()+(subject.value?'?subject='+encodeURIComponent(subject.value):'') : '';
  const sync=()=>{
    error.textContent='';
    if (!manual) name.value=address();
    ok.disabled=sending||!address()||!name.value.trim()||mode===2&&!mail.validity.valid;
  };
  name.addEventListener('input',()=>{manual=true;sync()});
  for (const control of [url,mail,subject,destinations]) {
    control.addEventListener('input',sync);
    control.addEventListener('change',sync);
  }
  const choices:Caption[]=[['原有文件或网页','Existing file or web page'],['本文档中的位置','Place in this document'],['电子邮件地址','Email address']];
  const buttons=choices.map((choice,i)=>button(label(choice),()=>pick(i)));
  const browse=button(label(['选择本地文件','Choose local file']),()=>{
    const path=location?.path;
    if (!path) return;
    openPathPicker(tools.app,{kind:'file',path,...optionalField('workspace', location?.workspace),
      title:label(['选择链接文件','Choose link target']),accept:tools.app.tr('confirm'),
      confirm:async([file])=>{
        if (!dialog.open || mode!==0 || release?.isCurrent?.()===false) return;
        const relative=relativeFileLink(path,file);
        if (!relative) {
          error.textContent=label(['请选择同一卷上的文件。','Choose a file on the same volume.']);
          return;
        }
        url.value=relative;
        sync();
      }});
  },'folder');
  browse.type='button';
  browse.disabled=!location?.path;
  if (browse.disabled) browse.title=label(['请先保存当前文档。','Save the document first.']);
  function pick(i:number) {
    mode=i;
    buttons.forEach((b,index)=>b.setAttribute('aria-pressed',String(i===index)));
    if (i===0) pane.replaceChildren(field(label(['地址','Address']),url),browse,element('small','',label([
      '支持 HTTP、HTTPS 网址。选取本地文件时仅保存相对路径。','Use HTTP or HTTPS. A local file is stored as a relative path.'])));
    if (i===1) pane.replaceChildren(element('span','',destinations.getAttribute('aria-label') ?? ''),destinations);
    if (i===2) pane.replaceChildren(field(mail.placeholder,mail),field(subject.placeholder,subject));
    sync();
    if (dialog.open) (i===0?url:i===1?destinations:mail).focus();
  }
  modes.append(...buttons);
  main.append(modes,pane);
  const remember=element('input');remember.type='checkbox';
  remember.checked=editing?.history===true;
  const historyLabel=element('label');
  historyLabel.append(remember,label(['将链接加入访问历史','Add link to visited history']));
  form.append(element('h2','',title),head,tip,main,historyLabel,error,footer);
  dialog.append(form);
  form.onsubmit=event=>{
    event.preventDefault();
    if (ok.disabled||sending) return;
    let href=address();
    const commands: WordDocumentEditCommand[]=[];
    const entry=destination();
    if (mode===1 && entry) {
      if (entry.href) href=entry.href;
      else if (entry.paragraph) {
        const id=stringValue(entry.paragraph.id);
        const previous=records(word.bookmarks).find(b=>b.startParagraphId===id && b.startOffset===0 && stringValue(b.name).startsWith('_Ref'));
        const mark=stringValue(previous?.name)||'_Ref'+crypto.randomUUID().replaceAll('-','');
        href='#'+mark;
        if (!previous) commands.push({kind:'word.insertBookmark' as const,name:mark,startParagraphId:id,endParagraphId:id,
          startOffset:0,endOffset:stringValue(entry.paragraph.text).length});
      }
    } else if (mode===0 && !(location?.path && /^\.\.?\//u.test(href)) && (!URL.canParse(href) || !/^https?:\/\//iu.test(href))) {
      error.textContent=label(['请输入完整的 HTTP 或 HTTPS 网址，或选择本地文件','Enter an HTTP or HTTPS address or choose a local file']);
      url.focus();
      return;
    }
    commit(href,false,commands);
  };
  function commit(href:string,unlink:boolean,commands: WordDocumentEditCommand[]=[]) {
    if(sending)return;
    if(release?.isCurrent && !release.isCurrent()){
      error.textContent=label(['原文已更改，请重新选择链接文字。','The document changed. Select the link text again.']);
      return;
    }
    const value=unlink?selected:name.value;
    const history=remember.checked || editing?.history!==undefined ? remember.checked : undefined;
    if(picture) commands.push({kind:'word.setImageProperties' as const,drawingId:stringValue(picture.drawingId),
      pictureLink:{href:unlink?null:href,...optionalField('expectedHref',editing?.href),tip:tip.value.trim(),...optionalField('history',history)}});
    else commands.unshift({kind:'word.setParagraph' as const,paragraphId:stringValue(paragraph.id),
      runs:linkedRuns(records(paragraph.runs),start,end,value,href,tip.value.trim(),history)});
    sending=ok.disabled=cancel.disabled=remove.disabled=true;
    tools.dispatch(changes(commands)).then(()=>{
      if(!picture)acceptedEnd=start+value.length;
      dialog.close();
    },(reason:unknown)=>{
      sending=cancel.disabled=remove.disabled=false;
      sync();
      error.textContent=String(reason instanceof Error?reason.message:reason);
    });
  };
  dialog.oncancel=event=>{if (sending) event.preventDefault()};
  dialog.onclose=()=>{
    dialog.remove();
    if(acceptedEnd!==undefined)release?.selectLink?.(stringValue(paragraph.id),start,acceptedEnd);
    release?.();
  };
  tools.app.popups.closeAll();
  (owner.closest('.document-pane')??document.body).append(dialog);
  dialog.showModal();
  if (editing) {
    tip.value=editing.tip;
    if (editing.href.startsWith('#')) {
      mode=1;
      destinations.selectedIndex=options.findIndex(o=>o.href?.toLowerCase()===editing.href.toLowerCase());
    } else if(/^mailto:/i.test(editing.href)) {
      mode=2;
      const address=new URL(editing.href);
      mail.value=address.pathname;
      subject.value=address.searchParams.get('subject')??'';
    } else url.value=editing.href;
  }
  pick(mode);
}

export function linkWordPicture(view: WordWorkbench, frame: HTMLElement, word: Fields, target: WordSelection,
  picture: Fields, editable: boolean) {
  if (!editable || picture.inParagraph !== true || word.trackChanges === true ||
      object(object(word.settings).documentProtection).enforcement === true) return;
  openWordLink(view.tools, frame, word, {paragraph: target.paragraph ?? {}, start: 0, end: 0, picture},
    undefined, view.wordLinkLocation?.());
}
