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
import { button, element } from '@mokrew/workbench/ui/elements';
import { arrangementActions, minimumObjects, type Arrangement } from './sheet-drawing-arrange.js';

type ObjectSelection = {
  signal:AbortSignal;
  available:()=>boolean;
  editable:()=>boolean;
  nodes:Map<HTMLElement,()=>void>;
  primary:()=>HTMLElement|undefined;
  clear:()=>void;
  focus:()=>void;
  changed:(ids:string[])=>void;
  arrange:(key:Arrangement)=>void;
  label:(zh:string,en:string)=>string;
};
export function worksheetObjectSelection(grid:HTMLElement,source:ObjectSelection) {
  const {signal,nodes,label}=source;
  let members:HTMLElement[]=[];
  let cancel:(()=>void)|undefined;
  let toolbar:HTMLElement|undefined;
  const selected=()=>{
    const active=source.primary();
    return members.length?members.slice():active?[active]:[];
  };
  function stop(){
    cancel?.();
    grid.removeAttribute('data-object-marquee');
  }
  function clear(){
    stop();
    for(const node of members){
      node.classList.remove('worksheet-selected-peer');
      node.style.removeProperty('translate');
    }
    members=[];
    toolbar?.remove();
    toolbar=undefined;
  }
  const reposition=()=>{
    if(!toolbar||!members.length)return;
    const bounds=grid.getBoundingClientRect();
    const boxes=members.map(n=>n.getBoundingClientRect());
    const left=Math.min(...boxes.map(b=>b.left)),right=Math.max(...boxes.map(b=>b.right));
    const top=Math.min(...boxes.map(b=>b.top)),bottom=Math.max(...boxes.map(b=>b.bottom));
    toolbar.hidden=left>=bounds.right||right<=bounds.left||top>=bounds.bottom||bottom<=bounds.top;
    const x=(left+right)/2-bounds.left-toolbar.offsetWidth/2;
    const y=top-bounds.top-toolbar.offsetHeight-30;
    toolbar.style.left=Math.max(0,Math.min(x,bounds.width-toolbar.offsetWidth))+'px';
    toolbar.style.top=Math.max(0,Math.min(y<0?bottom-bounds.top+9:y,bounds.height-toolbar.offsetHeight))+'px';
  };
  const ids=()=>selected().flatMap(n=>n.dataset.drawingId?[n.dataset.drawingId]:[]);
  function set(targets:HTMLElement[]){
    const primary=targets[0];
    if(!primary){source.clear();source.focus();return}
    clear();
    nodes.get(primary)?.();
    if(source.primary()!==primary)return;
    primary.focus({preventScroll:true});
    members=targets;
    for(const peer of members.slice(1))peer.classList.add('worksheet-selected-peer');
    source.changed(ids());
    if(members.length<2||!source.editable()||members.some(n=>!n.querySelector('.worksheet-drawing-handles')))return;
    toolbar=element('div','sheet-object-strip');
    toolbar.setAttribute('role','toolbar');
    toolbar.setAttribute('aria-label',label('排列所选对象','Arrange selected objects'));
    for(const [key,zh,en,glyph] of arrangementActions){
      const control=button(label(zh,en),()=>source.arrange(key),glyph);
      control.disabled=members.length<minimumObjects(key);
      toolbar.append(control);
    }
    toolbar.addEventListener('pointerdown',e=>e.stopPropagation());
    grid.append(toolbar);
    reposition();
  }
  function arm(){
    if(!source.available())return;
    if(grid.hasAttribute('data-object-marquee')){stop();return}
    source.clear();
    source.focus();
    grid.setAttribute('data-object-marquee','');
  }
  function begin(e:PointerEvent){
    if(e.button!==0||!source.available()||cancel||!(e.target instanceof Element))return;
    const armed=grid.hasAttribute('data-object-marquee');
    const target=e.target.closest<HTMLElement>('.worksheet-drawing[data-drawing-id]');
    const extend=e.metaKey||e.ctrlKey;
    if(!armed&&!extend&&target&&members.includes(target)&&target!==source.primary()){
      set([target,...members.filter(n=>n!==target)]);
      return;
    }
    if(!armed&&(!target||!extend||!nodes.has(target)||e.target.closest('input,textarea,button,select')))return;
    if(armed&&!e.target.closest('.worksheet-pane,.worksheet-cell-input,.worksheet-drawing'))return;
    e.preventDefault();
    e.stopPropagation();
    const marker=element('div','worksheet-object-marquee');
    grid.append(marker);
    const listeners=new AbortController();
    const pointer=e.pointerId;
    grid.setPointerCapture(pointer);
    function update(move:PointerEvent){
      const rect=grid.getBoundingClientRect();
      const left=Math.min(e.clientX,move.clientX),top=Math.min(e.clientY,move.clientY);
      const right=Math.max(e.clientX,move.clientX),bottom=Math.max(e.clientY,move.clientY);
      Object.assign(marker.style,{left:left-rect.left+'px',top:top-rect.top+'px',width:right-left+'px',height:bottom-top+'px'});
      return {left,top,right,bottom};
    }
    cancel=()=>{
      cancel=undefined;
      marker.remove();
      listeners.abort();
      if(grid.hasPointerCapture(pointer))grid.releasePointerCapture(pointer);
    };
    grid.addEventListener('pointermove',event=>{
      if(event.pointerId===pointer)update(event);
    },{signal:listeners.signal});
    grid.addEventListener('pointerup',event=>{
      if(event.pointerId!==pointer)return;
      const {left,right,top,bottom}=update(event);
      const hits=right-left<4&&bottom-top<4 ? target&&nodes.has(target)?[target]:[] :
        [...nodes.keys()].filter(node=>{
          const r=node.getBoundingClientRect();
          return node.isConnected&&r.width>0&&r.height>0&&r.left>=left&&r.right<=right&&r.top>=top&&r.bottom<=bottom;
        });
      stop();
      const next=new Map((extend?selected():[]).map(n=>[n.dataset.drawingId,n]));
      for(const [id,node] of new Map(hits.map(n=>[n.dataset.drawingId,n]))){
        if(extend&&next.has(id))next.delete(id);
        else next.set(id,node);
      }
      set([...next.values()]);
    },{signal:listeners.signal});
    for(const event of ['lostpointercapture','pointercancel'])grid.addEventListener(event,stop,{signal:listeners.signal});
  }
  grid.addEventListener('pointerdown',begin,{capture:true,signal});
  grid.addEventListener('keydown',event=>{
    if(event.key!=='Escape'||(!cancel&&!grid.hasAttribute('data-object-marquee')&&(!(event.target instanceof Node)||!toolbar?.contains(event.target))))return;
    event.preventDefault();event.stopPropagation();
    source.clear();source.focus();
  },{capture:true,signal});
  grid.addEventListener('scroll',reposition,{capture:true,signal});
  const observer=new ResizeObserver(reposition);
  observer.observe(grid);
  signal.addEventListener('abort',()=>{observer.disconnect();clear()},{once:true});
  return {arm,clear,ids,translate(x:number,y:number){
    for(const peer of members.slice(1))peer.style.translate=x||y?x+'px '+y+'px':'';
    if(toolbar)toolbar.hidden=!!(x||y);
  }};
}
