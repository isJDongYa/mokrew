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

export type NotePoint = { row:number; column:number; rowOffset:number; columnOffset:number };
export type SheetNoteAnchor = { from:NotePoint; to:NotePoint };
export type SheetReviewHint = { kind:'note'|'thread'; readOnly?:boolean; id?:string; author:string; text:string; visible?:boolean; anchor?:SheetNoteAnchor };
export type SheetNoteBox = { x:number; y:number; width:number; height:number };
type Location = { box:SheetNoteBox; cell:{x:number;y:number}; bounds:{left:number;right:number;top:number;bottom:number}; scale:number };
type Handle = 'move'|'width'|'height'|'both';

// The selection pane uses the worksheet's existing note renderer. Object focus
// and per-window visibility do not rewrite a thread or its legacy fallback.
type NoteObject = {ref:string;name:string;fallback?:string};
type NoteSelection = {
  active():NoteObject|undefined;
  visible(ref:string):boolean;
  pick(item?:NoteObject):void;
  show(refs:string[],visible:boolean):void;
  focus():boolean;
};
const noteObjects=new WeakMap<HTMLElement,NoteSelection>();
export const sheetNoteObjects=(grid?:HTMLElement)=>grid && noteObjects.get(grid);

export function mountSheetNoteBubbles(grid:HTMLElement,options:{
  signal:AbortSignal; label(zh:string,en:string):string; locate(ref:string,note:SheetReviewHint):Location|undefined;
  commit(ref:string,note:SheetReviewHint,box:SheetNoteBox):void;
  selectObject?(name?:string):void;
  restoreFocus?():void;
}) {
  const layer = element('div','worksheet-note-layer');
  grid.append(layer);
  let notes:ReadonlyMap<string,SheetReviewHint> = new Map<string, SheetReviewHint>();
  let pinned:readonly string[] = [];
  let picked:NoteObject|undefined;
  const visibility=new Map<string,boolean>();
  let hovered:string|undefined,editing:string|undefined;
  const mounted = new Map<string,ReturnType<typeof createBubble>>();

  function createBubble(ref:string,note:SheetReviewHint,layout:boolean) {
    const line = element('div','worksheet-note-line');
    line.setAttribute('aria-hidden','true');
    const bubble = element('div','worksheet-note-bubble');
    bubble.dataset.noteCell = ref;
    bubble.dataset.annotation = note.kind;
    bubble.toggleAttribute('data-layout',layout);
    bubble.setAttribute('role','note');
    bubble.setAttribute('aria-label',options.label(note.kind==='note' ? '备注 ' : '批注 ',note.kind==='note' ? 'Note ' : 'Comment ')+ref);
    let position:Location|undefined;
    let drag:{ id:number;control:HTMLButtonElement;x:number;y:number;box:SheetNoteBox;next:SheetNoteBox;part:Handle }|undefined;

    function draw(box:SheetNoteBox): void {
      Object.assign(bubble.style,{left:box.x+'px',top:box.y+'px',width:box.width+'px',height:box.height+'px'});
      if (!position) return;
      const {x,y} = position.cell;
      const dx = Math.min(box.x+box.width,Math.max(box.x,x))-x;
      const dy = Math.min(box.y+box.height,Math.max(box.y,y))-y;
      Object.assign(line.style,{left:x+'px',top:y+'px',width:Math.hypot(dx,dy)+'px',transform:`rotate(${Math.atan2(dy,dx)}rad)`});
    }
    function place(): void {
      position = options.locate(ref,note);
      line.hidden = bubble.hidden = !position;
      if (position) draw(drag?.next ?? position.box);
    }
    function adjusted(box:SheetNoteBox,part:Handle,dx:number,dy:number):SheetNoteBox {
      if(!position)return box;
      const {left,right,top,bottom} = position.bounds;
      if (part==='move') return {...box,x:clamp(box.x+dx,left,right-box.width),y:clamp(box.y+dy,top,bottom-box.height)};
      return {...box,
        width:part==='height' ? box.width : clamp(box.width+dx,Math.min(104,right-box.x),right-box.x),
        height:part==='width' ? box.height : clamp(box.height+dy,Math.min(48,bottom-box.y),bottom-box.y)};
    }
    function finish(apply:boolean):void {
      if (!drag) return;
      const done = drag;
      drag = undefined;
      delete bubble.dataset.dragging;
      if (done.control.hasPointerCapture(done.id)) done.control.releasePointerCapture(done.id);
      if (apply && (done.next.x!==done.box.x || done.next.y!==done.box.y || done.next.width!==done.box.width || done.next.height!==done.box.height)) {
        options.commit(ref,note,done.next);
      } else if (position) draw(position.box);
    }
    function bind(caption:string,part:Handle,css:string,value?:string):HTMLButtonElement {
      const control = button(caption,()=>{},undefined,css);
      if (value) control.textContent = value;
      control.dataset.noteHandle = part;
      control.addEventListener('pointerdown',event=>{
        if (event.button!==0 || !position || drag) return;
        event.preventDefault();
        event.stopPropagation();
        control.focus({preventScroll:true});
        drag = {id:event.pointerId,control,x:event.clientX,y:event.clientY,box:position.box,next:position.box,part};
        control.setPointerCapture(event.pointerId);
      });
      control.addEventListener('pointermove',event=>{
        if (!position || drag?.id!==event.pointerId) return;
        drag.next = adjusted(drag.box,drag.part,(event.clientX-drag.x)/position.scale,(event.clientY-drag.y)/position.scale);
        bubble.dataset.dragging = '';
        draw(drag.next);
      });
      control.addEventListener('pointerup',event=>{ if (drag?.id===event.pointerId) finish(true) });
      control.addEventListener('lostpointercapture',()=>finish(false));
      control.addEventListener('pointercancel',()=>finish(false));
      control.addEventListener('keydown',event=>{
        const movements:Record<string,[number,number]> = {ArrowLeft:[-1,0],ArrowRight:[1,0],ArrowUp:[0,-1],ArrowDown:[0,1]};
        const next = movements[event.key];
        if (event.key==='Escape') {
          event.preventDefault();
          event.stopPropagation();
          if (drag) finish(false);
          else closeLayout();
        } else if (next && position && !event.altKey && !event.ctrlKey && !event.metaKey) {
          event.preventDefault();
          event.stopPropagation();
          options.commit(ref,note,adjusted(position.box,part,next[0]*8,next[1]*8));
        }
      });
      return control;
    }
    bubble.append(layout ? bind(options.label('移动备注','Move note'),'move','worksheet-note-heading',note.author)
      : element('strong','worksheet-note-heading',note.author),element('p','worksheet-note-text',note.text));
    if (layout) {
      bubble.append(bind(options.label('调整备注宽度','Resize note width'),'width','worksheet-note-grip'),
        bind(options.label('调整备注高度','Resize note height'),'height','worksheet-note-grip'),
        bind(options.label('调整备注宽高','Resize note width and height'),'both','worksheet-note-grip'));
    }
    layer.append(line,bubble);
    return {bubble,layout,place,remove:()=>{finish(false); line.remove(); bubble.remove()}};
  }
  function render():void {
    const keys = new Set(pinned);
    for(const [ref,visible] of visibility) if(visible)keys.add(ref);else keys.delete(ref);
    if(picked)keys.add(picked.ref);
    if (hovered) keys.add(hovered);
    if (editing) keys.add(editing);
    for (const [ref,preview] of mounted) {
      if (keys.has(ref) && preview.layout===(ref===editing)) continue;
      preview.remove();
      mounted.delete(ref);
    }
    for (const ref of keys) {
      const note = notes.get(ref);
      if (!note) continue;
      const preview = mounted.get(ref) ?? createBubble(ref,note,ref===editing);
      mounted.set(ref,preview);
      const selected=picked?.ref===ref&&!editing;
      if(selected!==preview.bubble.hasAttribute('data-selected-note')){
        preview.bubble.toggleAttribute('data-selected-note',selected);
        if(selected)preview.bubble.tabIndex=-1;
        else preview.bubble.removeAttribute('tabindex');
        const fallback=selected?picked?.fallback:undefined;
        const title=preview.bubble.querySelector<HTMLElement>('.worksheet-note-heading');
        const text=preview.bubble.querySelector<HTMLElement>('.worksheet-note-text');
        if(title)title.textContent=fallback?itemAt(fallback.split('\n',1), 0):note.author;
        if(text)text.textContent=fallback?fallback.slice(fallback.indexOf('\n')+1).trim():note.text;
      }
      preview.place();
    }
  }
  function closeLayout():void {
    const ref = editing;
    editing = undefined;
    render();
    if (ref) grid.querySelector<HTMLElement>('td[data-cell="'+ref+'"] .worksheet-review-marker')?.focus({preventScroll:true});
  }
  function select(item?:NoteObject):void{
    if(item && (!notes.has(item.ref)||editing))return;
    if(!item&&!picked)return;
    picked=item;
    render();
    options.selectObject?.(item?.name);
    grid.dispatchEvent(new Event('worksheet-note-selection'));
  }
  const selection:NoteSelection={
    active:()=>picked,
    visible:ref=>picked?.ref===ref || (visibility.get(ref)??pinned.includes(ref)),
    pick:select,
    show(refs,visible){
      for(const ref of refs)if(notes.has(ref))visibility.set(ref,visible);
      if(!visible&&picked&&refs.includes(picked.ref))select();
      else render();
      grid.dispatchEvent(new Event('worksheet-note-selection'));
    },
    focus(){
      const target=picked&&mounted.get(picked.ref)?.bubble;
      if(!target||target.hidden)return false;
      target.focus({preventScroll:true});
      return true;
    },
  };
  noteObjects.set(grid,selection);
  grid.addEventListener('pointerdown',event=>{
    if(picked&&!(event.target instanceof Element&&event.target.closest('[data-selected-note]')))select();
  },{capture:true,signal:options.signal});
  grid.addEventListener('keydown',event=>{
    if(!picked||!(event.target instanceof Element&&event.target.closest('[data-selected-note]')))return;
    if(event.key==='Escape'){
      event.preventDefault();
      event.stopPropagation();
      select();options.restoreFocus?.();
    }
  },{capture:true,signal:options.signal});
  function clear():void {
    if(picked)options.selectObject?.();
    picked=undefined;
    visibility.clear();
    for (const item of mounted.values()) item.remove();
    mounted.clear();
    editing = hovered = undefined;
  }
  options.signal.addEventListener('abort',()=>{noteObjects.delete(grid);clear()},{once:true});
  return {
    reset(next:ReadonlyMap<string,SheetReviewHint>){
      clear();
      notes = next;
      pinned = [...next].flatMap(([ref,note])=>note.visible ? [ref] : []);
      render();
    },
    deselect:()=>select(),
    hover(ref?:string){ if (hovered!==ref) { hovered=ref; render() } },
    layout(ref:string){
      select();
      hovered = undefined;
      editing = ref;
      render();
      mounted.get(ref)?.bubble.querySelector('button')?.focus({preventScroll:true});
    },
    render,
  };
}

function clamp(value:number,minimum:number,maximum:number):number {
  return Math.max(minimum,Math.min(maximum,value));
}
