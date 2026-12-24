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
import { button, cursor, element, icon } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { finite, isList, object, omitUndefined, stringValue } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import type { PdfOutlineItemSnapshot } from '../engine/pdfRuntime/pdfTypes.js';
import type { PdfOperation } from './pdf-edit.js';

type AddBookmark = Extract<PdfOperation, {operation:'addOutlineItem'}>;
type ViewTarget = Pick<Extract<PdfOperation,{operation:'updateNamedDestination'}>, 'pageNumber'|'fit'|'parameters'>;
export type PdfBookmark = Pick<PdfOutlineItemSnapshot,'title'|'count'|'url'|'id'> & ViewTarget & {items:PdfBookmark[]};
export type BookmarkOperation = Extract<PdfOperation,{operation:'addOutlineItem'|'updateOutlineItem'|'moveOutlineItem'}>;

// Destinations can also come from a link or the document's opening action.
export function pdfViewTarget(source: unknown): ViewTarget {
  const {pageNumber,fit,parameters}=object(source);
  return omitUndefined({
    pageNumber:finite(pageNumber) ? pageNumber : undefined,
    fit:typeof fit==='string' ? fit : undefined,
    parameters:isList(parameters) ? parameters.map(value=>finite(value) ? value : null) : undefined,
  });
}

export function pdfBookmarks(source: unknown): PdfBookmark[] {
  if (!isList(source)) return [];
  return source.map(value=>{
    const item=object(value);
    return omitUndefined({
      ...pdfViewTarget(item),title:stringValue(item.title),items:pdfBookmarks(item.items),
      id:typeof item.id==='string' ? item.id : undefined,
      count:finite(item.count) ? item.count : undefined,
      url:typeof item.url==='string' ? item.url : undefined,
    });
  });
}
type Entry = { bookmark:PdfBookmark; control:HTMLButtonElement; group?:HTMLElement; parent?:Entry; children?:Entry[]; key:string };
type BookmarkEdit = { apply:(edit:BookmarkOperation)=>Promise<void>; destination:()=>Pick<AddBookmark,'pageNumber'|'view'> };

export function mountPdfBookmarkPane(app:Workbench, container:HTMLElement, bookmarks:PdfBookmark[], count:number,
  expanded:Map<string,boolean>, follow:(bookmark:PdfBookmark)=>void, signal:AbortSignal, edit?:BookmarkEdit) {
  const local = (label: readonly [string,string]) => officeLabel(app,label);
  const tree = element('div','pdf-bookmark-tree');
  tree.setAttribute('role','tree');
  tree.setAttribute('aria-label',local(['PDF 书签','PDF bookmarks']));
  const status = element('div','pdf-bookmark-status');
  status.setAttribute('role','status');
  status.hidden=true;
  container.replaceChildren(tree,status);
  const entries:Entry[]=[];
  const keyPrefix='pdf-bookmarks-'+crypto.randomUUID();
  let active:Entry|undefined;
  let current:Entry|undefined;
  let roots:Entry[]=[];
  const canFollow=(bookmark:PdfBookmark)=>bookmark.pageNumber!==undefined && Number.isSafeInteger(bookmark.pageNumber)
    && bookmark.pageNumber>0 && bookmark.pageNumber<=count;
  const reason=(bookmark:PdfBookmark)=>bookmark.url
    ? local(['此书签指向外部链接。','This bookmark points to an external link.'])
    : local(['书签的页面目标不可用。','The bookmark destination is unavailable.']);

  function setExpanded(entry:Entry, open:boolean): void {
    if (!entry.group) return;
    expanded.set(entry.key,open);
    entry.group.hidden=!open;
    entry.control.setAttribute('aria-expanded',String(open));
    const chevron=entry.control.querySelector('.pdf-bookmark-chevron');
    chevron?.replaceChildren(icon(open ? 'chevron-down' : 'chevron-right'));
  }
  function focus(entry:Entry): void {
    if (active) active.control.tabIndex=-1;
    active=entry;
    entry.control.tabIndex=0;
    entry.control.focus({preventScroll:true});
    entry.control.scrollIntoView({block:'nearest',inline:'nearest'});
  }
  function setCurrent(page:number): void {
    const next=current?.bookmark.pageNumber===page ? current : entries.find(entry=>entry.bookmark.pageNumber===page);
    if (next!==current) current?.control.removeAttribute('aria-current');
    current=next;
    current?.control.setAttribute('aria-current','location');
  }
  function open(entry:Entry): void {
    if (!canFollow(entry.bookmark)) {
      status.textContent=reason(entry.bookmark);
      status.hidden=false;
      return;
    }
    status.hidden=true;
    current?.control.removeAttribute('aria-current');
    current=entry;
    follow(entry.bookmark);
    setCurrent(Number(entry.bookmark.pageNumber));
  }

  function moveBookmark(entry:Entry,outlineId:string,event:PointerEvent):void {
    if (event.button!==0 || !edit || !(event.currentTarget instanceof Element)) return;
    event.preventDefault();event.stopPropagation();
    const grip=event.currentTarget, pointer=event.pointerId;
    const owner=new AbortController(),gesture=AbortSignal.any([owner.signal,signal]);
    let target:Entry|undefined;
    let drop:'before'|'after'|'inside'|undefined;
    grip.setPointerCapture(pointer);
    const cleanup=()=>{
      target?.control.removeAttribute('data-pdf-bookmark-drop');
      if (grip.hasPointerCapture(pointer)) grip.releasePointerCapture(pointer);
    };
    gesture.addEventListener('abort',cleanup,{once:true});
    grip.addEventListener('pointermove',next=>{
      if (!(next instanceof PointerEvent) || next.pointerId!==pointer) return;
      target?.control.removeAttribute('data-pdf-bookmark-drop');
      target=undefined;drop=undefined;
      const hit=document.elementFromPoint(next.clientX,next.clientY)?.closest('[data-pdf-bookmark]');
      const candidate=entries.find(row=>row.control===hit);
      if (!candidate || !candidate.bookmark.id || Math.hypot(next.clientX-event.clientX,next.clientY-event.clientY)<4) return;
      for (let ancestor:Entry|undefined=candidate;ancestor;ancestor=ancestor.parent) if (ancestor===entry) return;
      const bounds=candidate.control.getBoundingClientRect(),y=(next.clientY-bounds.top)/bounds.height;
      target=candidate;
      drop=y<.27?'before':y>.73?'after':'inside';
      target.control.dataset.pdfBookmarkDrop=drop;
    },{signal:gesture});
    grip.addEventListener('pointerup',next=>{
      if (!(next instanceof PointerEvent) || next.pointerId!==pointer) return;
      next.preventDefault();
      owner.abort();
      if (!target || !drop) return;
      const parent=drop==='inside' ? target : target.parent;
      const siblings=(parent ? parent.children ?? [] : roots).filter(row=>row!==entry);
      const position=drop==='inside' ? siblings.length+1 : siblings.indexOf(target)+(drop==='before'?1:2);
      if (parent) expanded.set(parent.key,true);
      app.act(()=>edit.apply({operation:'moveOutlineItem',outlineId,parentOutlineId:parent?.bookmark.id ?? null,position}));
    },{signal:gesture});
    for (const event of ['pointercancel','lostpointercapture']) grip.addEventListener(event,()=>owner.abort(),{signal:gesture});
    window.addEventListener('keydown',next=>{
      if (next.key==='Escape' && !next.isComposing) {next.preventDefault();next.stopPropagation();owner.abort()}
    },{signal:gesture,capture:true});
  }

  function append(values:PdfBookmark[], root:HTMLElement, depth:number, parent?:Entry): Entry[] {
    return values.map((bookmark,index)=>{
      const {id:outlineId,items:children}=bookmark;
      const title=bookmark.title || local(['书签','Bookmark']);
      const key=outlineId || (parent?.key ?? '')+'/'+index;
      const control=button(title,event=>{
        focus(entry);
        if (entry.group && (event.target instanceof Element && event.target.closest('.pdf-bookmark-chevron')
          || !canFollow(bookmark) && !bookmark.url)) setExpanded(entry,entry.group.hidden);
        else open(entry);
      },undefined,'office-nav-item pdf-bookmark-row');
      const entry:Entry={bookmark,control,...(parent !== undefined && { parent }),key};
      entries.push(entry);
      control.tabIndex=-1;
      control.setAttribute('role','treeitem');
      control.setAttribute('aria-level',String(depth));
      control.dataset.pdfBookmark=key;
      control.style.setProperty('--pdf-bookmark-level',String(depth-1));
      const label=element('span','pdf-bookmark-label',title);
      label.dir='auto';
      const chevron=element('span','pdf-bookmark-chevron');
      chevron.setAttribute('aria-hidden','true');
      control.replaceChildren(chevron,label);
      if (edit && outlineId) {
        const grip=icon('grip-vertical');
        grip.classList.add('pdf-bookmark-grip');
        grip.addEventListener('click',event=>{event.preventDefault();event.stopPropagation()},{signal});
        grip.addEventListener('pointerdown',event=>moveBookmark(entry,outlineId,event),{signal});
        control.append(grip);
      }
      if (!canFollow(bookmark) && !children.length) {
        control.setAttribute('aria-description',reason(bookmark));
        control.title=reason(bookmark);
        control.dataset.pdfBookmarkUnavailable='';
      } else control.title=title;
      root.append(control);
      if (children.length) {
        const group=element('div','pdf-bookmark-children');
        group.setAttribute('role','group');
        group.id=keyPrefix+'-'+entries.length;
        control.setAttribute('aria-owns',group.id);
        entry.group=group;
        root.append(group);
        entry.children=append(children,group,depth+1,entry);
        setExpanded(entry,expanded.get(key) ?? (bookmark.count ?? 0)>0);
      }
      control.addEventListener('focus',()=>{
        if (active && active!==entry) active.control.tabIndex=-1;
        active=entry;
        control.tabIndex=0;
      },{signal});
      control.addEventListener('contextmenu',event=>{
        event.preventDefault();
        focus(entry);
        const group=entry.group;
        app.popups.menu(cursor(event),[
          {label:local(['跳到此书签','Go to this bookmark']),disabled:!canFollow(bookmark),run:()=>open(entry)},
          ...(group ? [{label:group.hidden ? local(['展开书签','Expand bookmark']) : local(['折叠书签','Collapse bookmark']),
            run:()=>{ setExpanded(entry,group.hidden); focus(entry) }}] : []),
          ...(edit && outlineId ? [{label:local(['重命名书签','Rename bookmark']),separated:true,
            run:()=>app.form(control.getBoundingClientRect(),[{id:'title',label:local(['标题','Title']),value:title}],values=>
              edit.apply({operation:'updateOutlineItem',outlineId,title:values.title ?? ''}))},
          {label:local(['使用当前页和缩放','Use the current page and zoom']),run:()=>app.act(()=>
            edit.apply({operation:'updateOutlineItem',outlineId,...edit.destination()}))},
          {label:local(['在当前位置添加子书签','Add a child bookmark at the current view']),run:()=>{
            const destination=edit.destination();
            app.form(control.getBoundingClientRect(),[{id:'title',label:local(['标题','Title'])}],values=>
              edit.apply({operation:'addOutlineItem',parentOutlineId:outlineId,title:values.title ?? '',...destination}));
          }}] : []),
        ],{caption:!canFollow(bookmark) && !group ? reason(bookmark) : title});
      },{signal});
      return entry;
    });
  }
  roots=append(bookmarks,tree,1);
  if (entries[0]) entries[0].control.tabIndex=0;
  tree.addEventListener('keydown',event=>{
    if (!active || event.isComposing || event.altKey || event.ctrlKey || event.metaKey) return;
    const entry=active;
    const visible=entries.filter(value=>!value.control.closest('.pdf-bookmark-children[hidden]'));
    const index=visible.indexOf(entry);
    if (event.key==='ArrowRight' && entry.group) {
      if (entry.group.hidden) setExpanded(entry,true);
      else if (entry.children?.[0]) focus(entry.children[0]);
    } else if (event.key==='ArrowLeft') {
      if (entry.group && !entry.group.hidden) setExpanded(entry,false);
      else if (entry.parent) focus(entry.parent);
    } else if (event.key==='ArrowDown' || event.key==='ArrowUp' || event.key==='Home' || event.key==='End') {
      const next=visible[event.key==='Home' ? 0 : event.key==='End' ? visible.length-1 : index+(event.key==='ArrowDown' ? 1 : -1)];
      if (next) focus(next);
    } else return;
    event.preventDefault();
  },{signal});
  return setCurrent;
}
