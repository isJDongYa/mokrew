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
import { wordCanvasContext } from './word-dom.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { element } from '@mokrew/workbench/ui/elements';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

export type WordColorSampler = (apply:(hex:string)=>void,release?:()=>void)=>void;

// A color-managed screenshot can round a channel by one on an otherwise
// uniform fill. Recover the authored RGB only on an opaque paper or paragraph
// with matching, flat pixels. Keep the actual capture on art and gradients.
function sampledRgb(canvas:HTMLCanvasElement,x:number,y:number,hit:Element,page:HTMLElement) {
  const g=wordCanvasContext(canvas);
  const rgb=[...g.getImageData(x,y,1,1).data.slice(0,3)];
  if(hit!==page && !hit.matches('p[data-paragraph]') || x<1 || y<1 || x+1>=canvas.width || y+1>=canvas.height)return rgb;
  const style=getComputedStyle(hit);
  if(style.backgroundImage!=='none' || style.opacity!=='1' || hit===page && page.querySelector(':scope > .word-page-background-image'))return rgb;
  const match=/^rgb\((\d+), (\d+), (\d+)\)$/u.exec(style.backgroundColor);
  if(!match)return rgb;
  const fill=match.slice(1).map(Number);
  if(rgb.every((value,i)=>value===fill[i]) || rgb.some((value,i)=>Math.abs(value-itemAt(fill, i))>1))return rgb;
  const area=g.getImageData(x-1,y-1,3,3).data;
  return area.every((value,i)=>value===(i%4===3?255:rgb[i%4])) ? fill : rgb;
}

// Only sample the visible paper. The desktop's existing page clip verifies
// the renderer, the owner and the intersection before returning any pixels.
export function sampleWordColor(root:HTMLElement,life:AbortSignal,tools:OfficeTools,valid:()=>boolean,
  apply:(hex:string)=>void,release?:()=>void) {
  const capture=window.mokrew?.wordClip?.bind(window.mokrew);
  if(life.aborted||!valid()||root.hasAttribute('data-word-clipping')||!capture){
    release?.();
    return;
  }
  const clip=capture;
  const handle=new AbortController(),{signal}=handle;
  const stop=()=>handle.abort();
  const tip=element('div','word-color-sample');
  const prompt=tools.label(['在纸面上取色，Esc 取消','Pick a color on the page, Esc to cancel']);
  tip.textContent=prompt;
  tip.setAttribute('role','status');
  let version=0,pending=false;
  root.dataset.wordClipping='color';
  window.document.body.append(tip);
  life.addEventListener('abort',stop,{once:true});
  signal.addEventListener('abort',()=>{
    delete root.dataset.wordClipping;
    tip.remove();
    life.removeEventListener('abort',stop);
    release?.();
  });
  window.addEventListener('blur',stop,{signal});
  window.addEventListener('pointercancel',stop,{signal});
  window.addEventListener('keydown',event=>{
    if(event.key==='Escape'){event.preventDefault();event.stopImmediatePropagation()}
    stop();
  },{capture:true,signal});
  type Frame={page:HTMLElement;x:number;y:number;w:number;h:number};
  let cache:{frame:Frame;data:Promise<HTMLCanvasElement>}|undefined;
  async function read(frame:Frame){
    const {page,x,y,w,h}=frame;
    const rect=JSON.stringify([x,y,x+w,y+h]);
    page.dataset.wordClip=rect;
    tip.hidden=true;
    const image=new Image();
    try{
      await new Promise<void>(r=>requestAnimationFrame(()=>requestAnimationFrame(()=>r())));
      if(signal.aborted||!valid()||!page.isConnected)throw new Error(prompt);
      image.src='data:image/png;base64,'+await clip();
      await image.decode();
    }finally{
      if(page.dataset.wordClip===rect)delete page.dataset.wordClip;
      tip.hidden=false;
    }
    const canvas=document.createElement('canvas');
    canvas.width=image.width;canvas.height=image.height;
    wordCanvasContext(canvas, {willReadFrequently:true}).drawImage(image,0,0);
    return canvas;
  }
  function at(e:PointerEvent,commit:boolean){
    const hit=e.target instanceof Element?e.target:undefined;
    const page=hit?.closest<HTMLElement>('.office-page[data-word-section]');
    if(!hit||!page||!root.contains(page)||e.button>0){
      version++;
      if(commit)stop();
      else{tip.textContent=prompt;tip.style.removeProperty('--word-picked')}
      return;
    }
    e.preventDefault();e.stopImmediatePropagation();
    if(pending)return;
    if(!valid()){stop();return}
    const r=page.getBoundingClientRect(),b=root.getBoundingClientRect();
    const x=Math.ceil(Math.max(0,b.left,r.left)),y=Math.ceil(Math.max(0,b.top,r.top));
    const w=Math.floor(Math.min(innerWidth,b.right,r.right))-x,h=Math.floor(Math.min(innerHeight,b.bottom,r.bottom))-y;
    if(w<3||h<3){if(commit)stop();return}
    const frame={page,x,y,w,h};
    const last=cache?.frame;
    if(!cache||!last||last.page!==page||last.x!==x||last.y!==y||last.w!==w||last.h!==h)cache={frame,data:read(frame)};
    const data=cache.data;
    const request=++version;
    pending=commit;
    const clientX=e.clientX,clientY=e.clientY;
    tools.app.act(async()=>{
      try{
        const canvas=await data;
        if(signal.aborted||request!==version)return;
        if(!valid()||!page.isConnected){stop();return}
        const pixel=(value:number,size:number)=>Math.max(0,Math.min(size-1,Math.floor(value*size)));
        const rgb=sampledRgb(canvas,pixel((clientX-x)/w,canvas.width),pixel((clientY-y)/h,canvas.height),hit,page);
        const color='#'+rgb.map(n=>n.toString(16).padStart(2,'0')).join('').toUpperCase();
        if(commit){apply(color);stop();return}
        tip.textContent=color;
        tip.style.setProperty('--word-picked',color);
        tip.style.left=Math.max(8,Math.min(innerWidth-tip.offsetWidth-8,clientX+20))+'px';
        tip.style.top=(clientY+50<innerHeight?clientY+18:clientY-40)+'px';
      }catch(error){
        if(signal.aborted||request!==version)return;
        stop();throw error;
      }
    });
  }
  window.addEventListener('pointermove',e=>at(e,false),{capture:true,signal});
  window.addEventListener('pointerdown',e=>at(e,true),{capture:true,signal});
}
