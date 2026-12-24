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
import type { PdfHitShape } from './pdf-path-hit.js';

type Point={x:number;y:number};
type Part={operator:'M'|'L'|'C'|'Z';offset:number;count:number};
const svgNamespace='http://www.w3.org/2000/svg';

export function editablePdfVector(shape:PdfHitShape|undefined):boolean {
  return Boolean((shape?.source.vectorLayer===true || shape?.source.vertices===true) && !shape.clips.length && shape.local.points.length<=576
    && Math.abs(new DOMMatrix(shape.local.transform).inverse().a)<Infinity);
}

export function mountPdfVectorEditor(shape:PdfHitShape,options:{signal:AbortSignal;
  project:(p:Point)=>Point; locate:(x:number,y:number)=>Point; label:(control:boolean,index:number)=>string;
  commit:(points:number[])=>Promise<void>; report:(error:unknown)=>void; close:()=>void;
}) {
  const {points:encoded,transform}=shape.local;
  const coordinates:number[]=[];
  const parts:Part[]=[];
  const points:{offset:number;control:boolean}[]=[];
  for (let index=0; index<encoded.length;) {
    const opcode=itemAt(encoded, index++);
    const operator=(['M','L','C','Z'] as const)[opcode];
    if (!operator) return;
    const count=operator==='Z'?0:operator==='C'?3:1;
    const offset=coordinates.length;
    parts.push({operator,offset,count});
    for (let point=0;point<count;point++) points.push({offset:offset+point*2,control:count===3 && point<2});
    coordinates.push(...encoded.slice(index,index+count*2));
    index+=count*2;
  }
  const root=element('div','pdf-vector-edit');
  const svg=document.createElementNS(svgNamespace,'svg');
  svg.setAttribute('viewBox','0 0 1000 1000');
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('aria-hidden','true');
  const outline=document.createElementNS(svgNamespace,'path');
  const tangents=document.createElementNS(svgNamespace,'path');
  tangents.classList.add('pdf-vector-control-lines');
  svg.append(outline,tangents);root.append(svg);
  const mapped=new DOMMatrix(transform);
  const inverse=mapped.inverse();
  const handles=points.map(({control},index)=>{
    const handle=button(options.label(control,index+1),()=>{},undefined,'pdf-vector-point');
    handle.textContent='';
    handle.dataset.pdfVectorPoint=String(index);
    handle.toggleAttribute('data-control',control);
    handle.addEventListener('pointerdown',event=>start(event,index,handle),{signal:options.signal});
    root.append(handle);
    return handle;
  });
  function paint(values:number[]):void {
    const project=(offset:number)=>options.project(mapped.transformPoint({x:itemAt(values, offset),y:itemAt(values, offset+1)}));
    const coords=(offset:number)=>{const p=project(offset);return `${1000*p.x} ${1000*p.y}`};
    outline.setAttribute('d',parts.map(part=>part.operator+Array.from({length:part.count},(_,i)=>coords(part.offset+i*2)).join(' ')).join(' '));
    let before=0;
    tangents.setAttribute('d',parts.map(part=>{
      const incoming=before;
      if(part.count) before=part.offset+(part.count-1)*2;
      return part.operator==='C' ? `M${coords(incoming)} L${coords(part.offset)} M${coords(before)} L${coords(part.offset+2)}` : '';
    }).join(' '));
    for (const [index,{offset}] of points.entries()) {
      const p=project(offset);
      itemAt(handles, index).style.left=p.x*100+'%';itemAt(handles, index).style.top=p.y*100+'%';
    }
  }
  let active:AbortController|undefined;
  let cancelDrag:(()=>void)|undefined;
  let pending=false;
  function start(event:PointerEvent,index:number,handle:HTMLButtonElement):void {
    if (event.button!==0 || pending || active) return;
    event.preventDefault();event.stopPropagation();
    const owner=new AbortController();active=owner;
    const signal=AbortSignal.any([owner.signal,options.signal]);
    const original=inverse.transformPoint(options.locate(event.clientX,event.clientY));
    const {offset}=itemAt(points, index);
    const next=[...coordinates];
    let moved=false;
    let cancelled=false;
    cancelDrag=()=>{cancelled=true;paint(coordinates)};
    const move=(pointer:PointerEvent)=>{
      if (cancelled || event.pointerId!==pointer.pointerId || !moved && Math.hypot(pointer.clientX-event.clientX,pointer.clientY-event.clientY)<3) return;
      const current=inverse.transformPoint(options.locate(pointer.clientX,pointer.clientY));
      next[offset]=itemAt(coordinates, offset)+current.x-original.x;
      next[offset+1]=itemAt(coordinates, offset+1)+current.y-original.y;
      moved=true;paint(next);
    };
    handle.setPointerCapture(event.pointerId);
    handle.addEventListener('pointermove',move,{signal});
    handle.addEventListener('pointerup',pointer=>{
      if (pointer.pointerId!==event.pointerId) return;
      pointer.preventDefault();pointer.stopPropagation();move(pointer);
      owner.abort();
      if (moved && !cancelled) {
        pending=true;paint(next);
        void options.commit(next).catch((error: unknown) =>{paint(coordinates);options.report(error)}).finally(()=>{pending=false});
      }
    },{signal});
    handle.addEventListener('lostpointercapture',()=>owner.abort(),{signal,once:true});
    handle.addEventListener('pointercancel',()=>owner.abort(),{signal,once:true});
    signal.addEventListener('abort',()=>{
      active=undefined;
      cancelDrag=undefined;
      if (handle.hasPointerCapture(event.pointerId)) handle.releasePointerCapture(event.pointerId);
      paint(coordinates);
    },{once:true});
  }
  window.addEventListener('keydown',event=>{
    if (event.key!=='Escape' || event.isComposing) return;
    event.preventDefault();event.stopImmediatePropagation();
    if (cancelDrag) cancelDrag();
    else options.close();
  },{capture:true, signal:options.signal});
  paint(coordinates);
  return root;
}
