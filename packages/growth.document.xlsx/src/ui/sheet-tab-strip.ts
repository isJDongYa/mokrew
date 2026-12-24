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
import { itemAt } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Tab = { control: HTMLButtonElement; index: number };
type Model = {
  tabs: readonly Tab[];
  choose(index: number): void;
  add?: HTMLButtonElement;
  scroll(x: number): void;
  storage: string;
  signal: AbortSignal;
  gridId: string;
};

export function worksheetTabStrip(app: Workbench,tabs: HTMLElement,model: Model) {
  const label = (zh:string,en:string) => app.language.startsWith('zh') ? zh : en;
  const root = element('div','worksheet-tab-strip');
  const nav = element('div','worksheet-tab-navigation');
  const before = button(label('向左滚动工作表标签','Scroll worksheet tabs left'),()=>scrollTabs(-1),'chevron-left');
  const after = button(label('向右滚动工作表标签','Scroll worksheet tabs right'),()=>scrollTabs(1),'chevron-right');
  const all = button(label('所有工作表','All worksheets'),()=>app.popups.menu(all,model.tabs.map(({control,index})=>({
    label:control.getAttribute('aria-label') ?? '',checked:control.getAttribute('aria-selected')==='true',
    run:()=>model.choose(index),
  }))),'list');
  all.setAttribute('aria-haspopup','menu');
  const first = button(label('第一张工作表','First worksheet'),()=>model.choose(itemAt(model.tabs, 0).index),'chevrons-left');
  const last = button(label('最后一张工作表','Last worksheet'),()=>{const tab=model.tabs.at(-1);if(tab)model.choose(tab.index)},'chevrons-right');
  first.disabled = last.disabled = model.tabs.length < 2;
  nav.append(first,before,after,last);
  const extra=element('div','worksheet-tab-navigation worksheet-tab-list');
  extra.append(all);
  const labels=element('div','worksheet-tab-labels');
  labels.append(tabs,...(model.add?[model.add]:[]));
  const splitter = element('div','worksheet-tab-separator');
  splitter.tabIndex = 0;
  splitter.setAttribute('role','separator');
  splitter.setAttribute('aria-label',label('调整工作表标签宽度','Resize worksheet tabs'));
  splitter.setAttribute('aria-orientation','vertical');
  const rail = element('div','worksheet-tab-scrollbar');
  const track = element('div');
  rail.append(track);
  rail.tabIndex = 0;
  rail.setAttribute('role','scrollbar');
  rail.setAttribute('aria-controls',model.gridId);
  rail.setAttribute('aria-orientation','horizontal');
  rail.setAttribute('aria-valuemin','0');
  rail.setAttribute('aria-label',label('工作表水平滚动','Scroll worksheet horizontally'));
  root.append(nav,labels,extra,splitter,rail);

  let share = Number(localStorage.getItem(model.storage)) || 45;
  let drag: {pointer:number; x:number; start:number; width:number} | undefined;
  let maximum = 0;
  let current = 0;
  setShare(share);

  function setShare(value:number): void {
    share = Math.min(72,Math.max(18,value));
    root.style.setProperty('--worksheet-tab-width',share+'%');
    splitter.setAttribute('aria-valuenow',String(Math.round(share)));
  }
  splitter.setAttribute('aria-valuemin','18');
  splitter.setAttribute('aria-valuemax','72');
  splitter.addEventListener('pointerdown',event=>{
    if (event.button!==0 || drag) return;
    event.preventDefault();
    splitter.focus({preventScroll:true});
    splitter.setPointerCapture(event.pointerId);
    drag = {pointer:event.pointerId,x:event.clientX,start:share,width:root.getBoundingClientRect().width};
  });
  splitter.addEventListener('pointermove',event=>{
    if (event.pointerId===drag?.pointer && drag.width>0) setShare(drag.start + (event.clientX-drag.x)*100/drag.width);
  });
  function endDrag(commit:boolean): void {
    const source = drag;
    if (!source) return;
    drag = undefined;
    if (splitter.hasPointerCapture(source.pointer)) splitter.releasePointerCapture(source.pointer);
    if (commit) localStorage.setItem(model.storage,String(share));
    else setShare(source.start);
  }
  splitter.addEventListener('pointerup',event=>{ if (event.pointerId===drag?.pointer) endDrag(true) });
  splitter.addEventListener('lostpointercapture',()=>endDrag(false));
  splitter.addEventListener('pointercancel',()=>endDrag(false));
  splitter.addEventListener('keydown',event=>{
    if (event.key==='Escape' && drag) { event.preventDefault(); endDrag(false); return }
    if (!['ArrowLeft','ArrowRight'].includes(event.key)) return;
    event.preventDefault();
    setShare(share+(event.key==='ArrowLeft'?-2:2));
    localStorage.setItem(model.storage,String(share));
  });

  function scrollTabs(direction:number): void {
    tabs.scrollLeft += direction*Math.max(65,tabs.clientWidth*.75);
    updateButtons();
  }
  function updateButtons(): void {
    before.disabled = tabs.scrollLeft<1;
    after.disabled = tabs.scrollLeft+tabs.clientWidth>=tabs.scrollWidth-1;
  }
  function reveal(index:number): void {
    const control = model.tabs.find(tab=>tab.index===index)?.control;
    if (!control || !tabs.clientWidth) return;
    const target = control.getBoundingClientRect(), view = tabs.getBoundingClientRect();
    if (target.left<view.left) tabs.scrollLeft += target.left-view.left;
    else if (target.right>view.right) tabs.scrollLeft += target.right-view.right;
    updateButtons();
  }
  tabs.addEventListener('scroll',updateButtons,{passive:true});
  function updateViewport(max:number,x:number): void {
    maximum = Math.max(0,max);
    current = Math.min(maximum,Math.max(0,x));
    track.style.width = 'calc(100% + '+maximum+'px)';
    if (Math.abs(rail.scrollLeft-current)>.5) rail.scrollLeft = current;
    rail.setAttribute('aria-valuemax',String(Math.round(maximum)));
    rail.setAttribute('aria-valuenow',String(Math.round(current)));
  }
  rail.addEventListener('scroll',()=>{
    if (Math.abs(rail.scrollLeft-current)>1) model.scroll(Math.min(maximum,rail.scrollLeft));
  },{passive:true});
  const observer = new ResizeObserver(()=>{
    updateButtons();
    updateViewport(maximum,current);
  });
  observer.observe(tabs);
  observer.observe(rail);
  model.signal.addEventListener('abort',()=>{endDrag(false);observer.disconnect()},{once:true});
  return {root,reveal,updateViewport};
}
