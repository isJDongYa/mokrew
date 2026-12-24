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
import { object, numbers } from '@mokrew/contracts/field-values';
import { isBox } from '@mokrew/contracts/pdf-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type Box=[number,number,number,number];
type Point={x:number;y:number};
type Page={stage:HTMLElement;surface:HTMLElement;screen:(x:number,y:number)=>Point;place:(element:HTMLElement,box:Box)=>void};
type Entry={id:string;parent:string;page:Page;anchor:Box;box?:Box;open:boolean;note:HTMLElement;
  trigger?:HTMLButtonElement;connector:SVGSVGElement;line:SVGLineElement};

const svg='http://www.w3.org/2000/svg';
function rect(value:unknown):Box|undefined {
  if (isBox(value) && value[2]>value[0] && value[3]>value[1]) return value;
  return undefined;
}

export function pdfCommentPopups(app:Workbench,viewport:HTMLElement,signal:AbortSignal,
  state:Map<string,boolean>,editable:boolean,available:()=>boolean) {
  const local=(zh:string,en:string)=>officeLabel(app,[zh,en]);
  const pages=new Map<HTMLElement,Entry[]>();
  let hovered:Entry|undefined, candidate:Entry|undefined, timer=0, frame=0;
  const entries=()=>[...pages.values()].flat();
  const pinned=(entry:Entry)=>state.get(entry.id) ?? entry.open;
  const enabled=()=>!editable || available();
  const clamp=(value:number,min:number,max:number)=>Math.max(min,Math.min(max,value));
  const screenBox=(page:Page,[left,bottom,right,top]:Box)=>{
    const a=page.screen(left,bottom),b=page.screen(right,top);
    return {left:Math.min(a.x,b.x),top:Math.min(a.y,b.y),width:Math.abs(a.x-b.x),height:Math.abs(a.y-b.y)};
  };

  function position(entry:Entry):void {
    const {page,note,connector,line,anchor}=entry;
    if (note.hidden || !note.isConnected) return;
    const stage=page.stage.getBoundingClientRect(), view=viewport.getBoundingClientRect();
    if (!stage.width || !stage.height || !view.width || !view.height) return;
    const source=screenBox(page,anchor);
    const x=source.left+source.width/2,y=source.top+source.height/2;
    const original=entry.box ? screenBox(page,entry.box) : undefined;
    note.style.left=original ? original.left*100+'%' : (source.left+source.width)*100+'%';
    note.style.top=original ? original.top*100+'%' : source.top*100+'%';
    note.style.width=original ? original.width*100+'%' : '13rem';
    note.style.height=original ? original.height*100+'%' : '';
    note.style.maxWidth=Math.max(1,view.width-12)+'px';
    note.style.maxHeight=Math.max(1,view.height-12)+'px';
    note.style.translate='none';
    const box=note.getBoundingClientRect(), ax=stage.left+x*stage.width, ay=stage.top+y*stage.height;
    const left=stage.left+source.left*stage.width,right=left+source.width*stage.width;
    const desiredX=box.right>view.right-6 ? left-box.width-9 : original ? box.left : right+9;
    const desiredY=box.bottom>view.bottom-6 ? ay-box.height-8 : box.top;
    const nx=clamp(desiredX,view.left+6,view.right-box.width-6),ny=clamp(desiredY,view.top+6,view.bottom-box.height-6);
    note.style.translate=(nx-box.left)+'px '+(ny-box.top)+'px';
    const destinationX=clamp(ax,nx,nx+box.width),destinationY=clamp(ay,ny,ny+box.height);
    line.setAttribute('x1',String(x*1000));
    line.setAttribute('y1',String(y*1000));
    line.setAttribute('x2',String((destinationX-stage.left)/stage.width*1000));
    line.setAttribute('y2',String((destinationY-stage.top)/stage.height*1000));
    connector.style.visibility=destinationX===ax && destinationY===ay ? 'hidden' : '';
  }

  function refresh():void {
    cancelAnimationFrame(frame);
    frame=requestAnimationFrame(()=>{
      for (const entry of entries()) {
        const open=pinned(entry), shown=enabled() && !entry.page.stage.hidden && (open || hovered===entry);
        entry.note.hidden=!shown;
        entry.connector.style.display=shown ? '' : 'none';
        entry.note.toggleAttribute('data-pinned',open);
        entry.trigger?.setAttribute('aria-expanded',String(shown));
        if (shown) position(entry);
      }
    });
  }
  function setOpen(entry:Entry,open:boolean,focus=false):void {
    state.set(entry.id,open);
    if (hovered===entry) hovered=undefined;
    if (candidate===entry) { candidate=undefined; clearTimeout(timer) }
    refresh();
    if (focus) (entry.trigger ?? viewport).focus({preventScroll:true});
  }
  function hover(page?:HTMLElement,parent?:string):void {
    const next=(page && enabled() ? pages.get(page) : undefined)?.find(entry=>entry.parent===parent && !pinned(entry));
    if (candidate===next) return;
    candidate=next;
    hovered=undefined;
    clearTimeout(timer);
    if (next) timer=window.setTimeout(()=>{hovered=next;refresh()},420);
    refresh();
  }
  function remove(page:HTMLElement):void {
    for (const entry of pages.get(page) ?? []) {
      if (candidate===entry) hover();
      entry.trigger?.remove();
      entry.note.remove();
      entry.connector.remove();
    }
    pages.delete(page);
  }
  function mount(page:Page,annotations:Fields[]):void {
    remove(page.stage);
    const visible=annotations.filter(item=>item.screenVisible!==false && !(Number(item.flags)&(2|32)));
    const parents=new Map(visible.filter(item=>typeof item.popupRef==='string').map(item=>[item.popupRef,item]));
    const authored=visible.filter(item=>item.subtype==='Popup').flatMap(item=>{
      const parent=parents.get(item.ref);
      return parent && (!item.parentRef || item.parentRef===parent.ref) ? [{item,parent}] : [];
    });
    const standalone=visible.filter(item=>item.subtype==='Text' && !item.popupRef && stringValue(item.contents)).map(item=>({item,parent:item}));
    const added:Entry[]=[];
    pages.set(page.stage,added);
    for (const {item,parent} of [...authored,...standalone]) {
      const anchor=rect(parent.rect), box=item===parent ? undefined : rect(item.rect);
      if (!anchor || item!==parent && !box) continue;
      const id=stringValue(item.id);
      const presentation=item===parent ? parent : object(item.popupPresentation);
      const label=stringValue(presentation.title) || local('批注','Comment');
      const note=element('section','pdf-popup-note');
      note.hidden=true;
      note.dataset.pdfPopup=id;
      note.setAttribute('role','group');
      note.setAttribute('aria-label',label);
      const heading=element('div','pdf-popup-heading');
      const color=presentation.color;
      if (numbers(color)) {
        const [gray=0,,,black=0]=color;
        const channels=color.length===1 ? [gray,gray,gray] : color.length===4
          ? color.slice(0,3).map(channel=>(1-channel)*(1-black)) : color;
        if (channels.length===3) heading.style.setProperty('--pdf-popup-color',`rgb(${channels.map(value=>value*255).join(' ')})`);
      }
      const content=element('div','pdf-popup-content',stringValue(presentation.contents));
      if (typeof presentation.language==='string') content.lang=presentation.language;
      const connector=document.createElementNS(svg,'svg');
      connector.classList.add('pdf-popup-connector');
      connector.dataset.pdfPopupConnector=id;
      connector.setAttribute('viewBox','0 0 1000 1000');
      connector.setAttribute('preserveAspectRatio','none');
      connector.setAttribute('aria-hidden','true');
      connector.style.display='none';
      const line=document.createElementNS(svg,'line');
      connector.append(line);
      const entry:Entry={id,parent:stringValue(parent.id),page,anchor,...(box !== undefined && { box }),note,connector,line,open:item.open===true};
      heading.append(element('strong','',label),button(local('关闭批注','Close comment'),()=>setOpen(entry,false,true),'x'));
      note.append(heading,content);
      note.addEventListener('keydown',event=>{
        if (event.key!=='Escape') return;
        event.stopPropagation();
        setOpen(entry,false,true);
      });
      if (!editable) {
        const trigger=button(local('打开批注 · ','Open comment · ')+label,()=>setOpen(entry,!pinned(entry)),undefined,'pdf-internal-link');
        trigger.textContent='';
        trigger.dataset.pdfPopupTrigger=id;
        trigger.addEventListener('pointerenter',()=>hover(page.stage,entry.parent));
        trigger.addEventListener('pointerleave',()=>hover());
        page.place(trigger,anchor);
        page.surface.append(trigger);
        entry.trigger=trigger;
      }
      page.stage.append(connector,note);
      added.push(entry);
    }
    refresh();
  }
  viewport.addEventListener('pointerdown',event=>{
    if (event.button!==0 || !(event.target instanceof Element) || event.target.closest(
      '.pdf-popup-note,[data-pdf-popup-trigger],.pdf-annotation-transform,.pdf-annotation-vertex')) return;
    hover();
    for (const entry of entries()) {
      if (entry.note.hidden || entry.note.contains(event.target)) continue;
      const stage=entry.page.stage.getBoundingClientRect(),bound=screenBox(entry.page,entry.anchor);
      const x=(event.clientX-stage.left)/stage.width,y=(event.clientY-stage.top)/stage.height;
      if (x<bound.left || x>bound.left+bound.width || y<bound.top || y>bound.top+bound.height) setOpen(entry,false);
    }
  },{signal,capture:true});
  viewport.addEventListener('scroll',refresh,{signal,passive:true});
  window.addEventListener('resize',refresh,{signal,passive:true});
  signal.addEventListener('abort',()=>{
    clearTimeout(timer);
    cancelAnimationFrame(frame);
    for (const page of pages.keys()) remove(page);
    cancelAnimationFrame(frame);
  },{once:true});
  return {mount,remove,refresh,hover,has:(page:HTMLElement)=>pages.has(page),toggle(page:HTMLElement,parent:string) {
    const entry=pages.get(page)?.find(item=>item.parent===parent);
    if (entry) setOpen(entry,!pinned(entry));
  }};
}
