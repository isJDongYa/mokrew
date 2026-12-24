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
import { element } from '@mokrew/workbench/ui/elements';
import { itemAt, isList, numbers, numeric, object, records, stringValue } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { pdfEditableAnnotation } from './office-pdf-annotations.js';

type Point={x:number;y:number};
type Range=[number,number];
type Target={page:number;stage:HTMLElement;surface:HTMLElement;coordinates:Point;radius:number;annotations:unknown;toPaper:(point:Point)=>Point};
const svg='http://www.w3.org/2000/svg';

function cutInk(paths:number[][],centers:Point[],radius:number):{paths:number[][];cut:boolean} {
  let cut=false;
  const output:number[][]=[];
  for (const path of paths) {
    let retained:number[]=[];
    const flush=()=>{if(retained.length>=4) output.push(retained);retained=[]};
    for (let i=0;i<path.length-2;i+=2) {
      const x=itemAt(path, i),y=itemAt(path, i+1),dx=itemAt(path, i+2)-x,dy=itemAt(path, i+3)-y;
      const a=dx*dx+dy*dy;
      if (!a) continue;
      const hits:Range[]=[];
      for (const point of centers) {
        const ox=point.x-x,oy=point.y-y;
        const projected=(ox*dx+oy*dy)/a;
        const distance=(ox-projected*dx)**2+(oy-projected*dy)**2;
        if (distance>=radius*radius) continue;
        const half=Math.sqrt((radius*radius-distance)/a);
        const start=Math.max(0,projected-half),end=Math.min(1,projected+half);
        if (start<end) hits.push([start,end]);
      }
      hits.sort((left,right)=>left[0]-right[0]);
      const emit=(from:number,to:number)=>{
        if (!retained.length) retained.push(x+dx*from,y+dy*from);
        retained.push(x+dx*to,y+dy*to);
      };
      let start=0;
      for (const [left,right] of hits) {
        if (right<=start) continue;
        if (left>start) emit(start,left);
        flush();
        start=right;
        cut=true;
      }
      if (start<1) emit(start,1);
    }
    flush();
  }
  return {paths:output,cut};
}

export function mountPdfInkEraser(viewport:HTMLElement,lifetime:AbortSignal,strategy:'stroke'|'path',
  locate:(event:PointerEvent)=>Target|undefined,commit:(edits:Fields[])=>void,finished:()=>void) {
  const owner=new AbortController(),signal=AbortSignal.any([owner.signal,lifetime]);
  const cursor=element('div','pdf-ink-eraser-cursor');
  const preview=document.createElementNS(svg,'svg');
  preview.classList.add('pdf-ink-eraser-preview');
  preview.setAttribute('viewBox','0 0 1000 1000');
  preview.setAttribute('preserveAspectRatio','none');
  preview.setAttribute('aria-hidden','true');
  let current:Target|undefined,pointer:number|undefined;
  let centers:Point[]=[];
  const stop=(event:Event)=>{event.preventDefault();event.stopImmediatePropagation()};
  const cancel=()=>owner.abort();
  const pathOf=(item:Fields)=>isList(item.inkList) ? item.inkList.filter((path):path is number[]=>
    numbers(path) && path.length>=4 && path.length%2===0) : [];
  function add(point:Point,radius:number):void {
    const last=centers.at(-1);
    const count=last ? Math.max(1,Math.ceil(Math.hypot(point.x-last.x,point.y-last.y)/Math.max(1,radius*.5))) : 1;
    const available=Math.min(count,4096-centers.length);
    for (let i=1;i<=available;i++) centers.push(last ? {x:last.x+(point.x-last.x)*i/count,y:last.y+(point.y-last.y)*i/count} : point);
  }
  function affected(target:Target,samples:Point[]) {
    return records(target.annotations).flatMap(item=>{
      if (item.subtype!=='Ink' || item.path || item.screenVisible===false || !pdfEditableAnnotation(item) || numeric(item.flags)&512) return [];
      const native=pathOf(item);
      if (!native.length) return [];
      const width=numeric(object(item.borderStyle).width)||1;
      const result=cutInk(native,samples,target.radius+width*.5);
      return result.cut ? [{item,native,kept:result.paths}] : [];
    });
  }
  function paint(target:Target,event:PointerEvent):void {
    cursor.style.left=event.clientX+'px';cursor.style.top=event.clientY+'px';
    if (!cursor.isConnected) viewport.append(cursor);
    const hits=affected(target,centers.length ? centers : [target.coordinates]);
    cursor.toggleAttribute('data-pdf-ink-hit',hits.length>0);
    preview.replaceChildren(...hits.flatMap(({native})=>native.map(coords=>{
      const line=document.createElementNS(svg,'polyline');
      const points: string[]=[];
      for (let i=0;i<coords.length;i+=2) {
        const mapped=target.toPaper({x:itemAt(coords, i),y:itemAt(coords, i+1)});points.push(`${mapped.x*1000},${mapped.y*1000}`);
      }
      line.setAttribute('points',points.join(' '));
      return line;
    })));
    if (preview.parentElement!==target.surface) target.surface.append(preview);
  }
  viewport.addEventListener('pointerdown',event=>{
    if (event.button!==0 || pointer!==undefined) return;
    const target=locate(event);
    if (!target) return;
    stop(event);
    current=target;pointer=event.pointerId;centers=[];
    add(target.coordinates,target.radius);
    target.stage.setPointerCapture(pointer);
    paint(target,event);
  },{capture:true,signal});
  viewport.addEventListener('pointermove',event=>{
    const target=locate(event);
    if (!target || current && (target.page!==current.page || event.pointerId!==pointer)) return;
    if (pointer!==undefined) {stop(event);add(target.coordinates,target.radius)}
    paint(target,event);
  },{capture:true,signal});
  viewport.addEventListener('pointerup',event=>{
    if (!current || event.pointerId!==pointer) return;
    stop(event);
    const target=locate(event);
    if (target?.page===current.page) add(target.coordinates,target.radius);
    const {page}=current;
    const edits=affected(current,centers).map(({item,kept})=>strategy==='path' && kept.length
      ? {operation:'updateInkAnnotation',annotationId:stringValue(item.id),pageNumber:page,inkList:kept}
      : {operation:'deleteAnnotation',annotationId:stringValue(item.id),pageNumber:page});
    cancel();
    commit(edits);
  },{capture:true,signal});
  const release=(event:PointerEvent)=>{if (event.pointerId===pointer) cancel()};
  viewport.addEventListener('pointercancel',release,{signal});
  viewport.addEventListener('lostpointercapture',release,{signal});
  viewport.addEventListener('pointerleave',()=>{if (pointer===undefined) {cursor.remove();preview.remove()}},{signal});
  window.addEventListener('keydown',event=>{if(event.key==='Escape'&&!event.isComposing){stop(event);cancel()}},{capture:true,signal});
  signal.addEventListener('abort',()=>{
    if (pointer!==undefined && current?.stage.hasPointerCapture(pointer)) current.stage.releasePointerCapture(pointer);
    cursor.remove();preview.remove();finished();
  },{once:true});
  return cancel;
}
