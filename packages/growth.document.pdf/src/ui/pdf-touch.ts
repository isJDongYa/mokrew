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
type Point={x:number;y:number};
type Stop={node:Text;offset:number};
type Gesture={
  viewport:HTMLElement;
  signal:AbortSignal;
  canSelect:()=>boolean;
  enabled:()=>boolean;
  textPoint:(stage:HTMLElement,x:number,y:number,closest:boolean)=>Stop|undefined;
  word:(start:Stop)=>{start:number;end:number}|undefined;
  zoom:(stage:HTMLElement,center:Point,factor:number)=>void;
};

export function bindPdfTouch({viewport,signal,canSelect,enabled,textPoint,word,zoom}:Gesture) {
  const fingers=new Map<number,Point>();
  let pen:number|undefined;
  let timer=0;
  let page:HTMLElement|undefined;
  let handles:HTMLElement[]=[];
  let edge:'start'|'end'|undefined;
  let other:Stop|undefined;
  let origin:Point|undefined;
  let moved=false;
  let selected=false;
  let preventClickUntil=0;
  const listener={capture:true,passive:false,signal};
  const stop=(event:Event)=>{event.preventDefault();event.stopImmediatePropagation()};
  const clear=()=>{
    window.clearTimeout(timer);
    handles.forEach(item=>item.remove());
    handles=[];other=undefined;edge=undefined;selected=false;
  };
  const reset=()=>{
    clear(); fingers.clear(); page=undefined; origin=undefined; pen=undefined;
  };
  function draw() {
    const selection=window.getSelection();
    if (!selected || !selection?.rangeCount || selection.isCollapsed || !canSelect()) return clear();
    const range=selection.getRangeAt(0);
    for (const [index,begin] of [true,false].entries()) {
      const node=begin ? range.startContainer : range.endContainer;
      const stage=node.parentElement?.closest<HTMLElement>('.pdf-stage');
      if (!stage || !viewport.contains(stage)) return clear();
      const rect=stage.getBoundingClientRect();
      const position=range.cloneRange();
      position.collapse(begin);
      const caret=position.getBoundingClientRect();
      if (!rect.width || !caret.height) return clear();
      const handle=handles[index] ?? document.createElement('span');
      handle.className='pdf-touch-handle';
      handle.dataset.edge=begin?'start':'end';
      handle.setAttribute('aria-hidden','true');
      handle.style.left=(caret.left-rect.left)*100/rect.width+'%';
      handle.style.top=((begin ? caret.top : caret.bottom)-rect.top)*100/rect.height+'%';
      if (handle.parentElement!==stage) stage.append(handle);
      handles[index]=handle;
    }
  }
  function hold(stage:HTMLElement,at:Point) {
    if (fingers.size!==1 || !canSelect() || moved || !stage.isConnected) return;
    const point=textPoint(stage,at.x,at.y,false);
    const span=point && word(point);
    if (!point || !span) return;
    selected=true;
    viewport.focus({preventScroll:true});
    window.getSelection()?.setBaseAndExtent(point.node,span.start,point.node,span.end);
    draw();
  }
  function pinch() {
    const [a,b]=fingers.values();
    if (!a || !b) return;
    return {length:Math.hypot(b.x-a.x,b.y-a.y),x:(a.x+b.x)/2,y:(a.y+b.y)/2};
  }
  viewport.addEventListener('pointerdown',event=>{
    if (event.pointerType!=='touch') {
      if (event.pointerType==='pen') {
        clear();fingers.clear();pen=event.pointerId;
      } else if (pen!==undefined) return stop(event);
      else clear();
      return;
    }
    if (pen!==undefined || event.width>=45 || event.height>=45 || fingers.size>=2) return stop(event);
    if (!enabled() || !(event.target instanceof Element)
      || event.target.closest('button,a,input,select,textarea,[contenteditable=true],[data-pdf-link],[role=button]')) return;
    const stage=event.target.closest<HTMLElement>('.pdf-stage') ?? page;
    if (!stage) return;
    stop(event);
    window.clearTimeout(timer);
    const point={x:event.clientX,y:event.clientY};
    fingers.set(event.pointerId,point);
    try {viewport.setPointerCapture(event.pointerId)} catch { /* Pointer ended before capture. */ }
    if (fingers.size>1) {
      clear();moved=true;
      return;
    }
    page=stage;origin=point;moved=false;
    const handle=event.target.closest<HTMLElement>('.pdf-touch-handle');
    const selection=window.getSelection();
    if (handle && selection?.rangeCount) {
      edge=handle.dataset.edge==='start' ? 'start':'end';
      const range=selection.getRangeAt(0);
      const node=edge==='start'?range.endContainer:range.startContainer;
      if (node instanceof Text) other={node,offset:edge==='start'?range.endOffset:range.startOffset};
      return;
    }
    clear();
    if (selection?.anchorNode && viewport.contains(selection.anchorNode)) selection.removeAllRanges();
    if (canSelect()) timer=window.setTimeout(()=>hold(stage,point),500);
  },listener);
  viewport.addEventListener('pointermove',event=>{
    if (event.pointerType!=='touch') return;
    const previous=fingers.get(event.pointerId);
    if (pen!==undefined || !previous) {
      if (pen!==undefined || viewport.dataset.pdfDrawing==='ink') stop(event);
      return;
    }
    stop(event);
    const point={x:event.clientX,y:event.clientY};
    const before=pinch();
    fingers.set(event.pointerId,point);
    if (before && page) {
      const after=pinch();
      if(!after)return;
      if (before.length>8 && after.length>8) zoom(page,before,after.length/before.length);
      viewport.scrollBy(before.x-after.x,before.y-after.y);
      return;
    }
    if (edge && other) {
      const stage=document.elementFromPoint(point.x,point.y)?.closest<HTMLElement>('.pdf-stage') ?? page;
      if (!stage || !viewport.contains(stage)) return;
      const at=textPoint(stage,point.x,point.y,true);
      if (at && (at.node!==other.node || at.offset!==other.offset)) {
        window.getSelection()?.setBaseAndExtent(other.node,other.offset,at.node,at.offset);
        draw();
      }
      return;
    }
    if (selected || !moved && origin && Math.hypot(point.x-origin.x,point.y-origin.y)<5) return;
    window.clearTimeout(timer);
    moved=true;
    viewport.scrollBy(previous.x-point.x,previous.y-point.y);
  },listener);
  const end=(event:PointerEvent)=>{
    if (event.pointerId===pen) {pen=undefined;return}
    if (event.pointerType!=='touch') return;
    if (!fingers.delete(event.pointerId)) {
      if (pen!==undefined || viewport.dataset.pdfDrawing==='ink') stop(event);
      return;
    }
    stop(event);
    window.clearTimeout(timer);
    if (selected || moved || viewport.dataset.pdfDrawing==='ink') preventClickUntil=performance.now()+400;
    if (!fingers.size) {page=undefined;edge=undefined;other=undefined}
    if (event.type==='pointercancel') clear();
  };
  viewport.addEventListener('pointerup',end,listener);
  viewport.addEventListener('pointercancel',end,listener);
  viewport.addEventListener('lostpointercapture',event=>{
    if (event.pointerId===pen || fingers.has(event.pointerId)) end(event);
  },listener);
  viewport.addEventListener('contextmenu',event=>{if (fingers.size || selected) stop(event)},listener);
  viewport.addEventListener('click',event=>{
    if (event instanceof PointerEvent && event.pointerType==='touch' && performance.now()<preventClickUntil) stop(event);
  },listener);
  document.addEventListener('selectionchange',()=>{if (selected) draw()},{signal});
  window.addEventListener('blur',reset,{signal});
  signal.addEventListener('abort',reset,{once:true});
}
