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
import { itemAt, numbers } from '@mokrew/contracts/field-values';
import { button, element } from '@mokrew/workbench/ui/elements';

type Point = { x:number; y:number };
type Box = [number,number,number,number];

export function pdfAnnotationVertices(value: unknown,minimum=3): Point[] | undefined {
  if (!numbers(value) || value.length<minimum*2 || value.length%2) return;
  const points:Point[]=[];
  for (let index=0; index<value.length; index+=2) {
    const x=value[index],y=value[index+1];
    if(x===undefined||y===undefined)return;
    points.push({x,y});
  }
  return points;
}

export function hitPdfVertexPath(vertices:Point[], point:Point, tolerance:number, filled:boolean, closed=true): boolean {
  let inside=false;
  for (const [index,a] of vertices.entries()) {
    if (!closed && index===vertices.length-1) return Math.hypot(point.x-a.x,point.y-a.y)<=tolerance;
    const b=itemAt(vertices, (index+1)%vertices.length);
    const dx=b.x-a.x,dy=b.y-a.y;
    const length=dx*dx+dy*dy;
    const at=length ? Math.max(0,Math.min(1,((point.x-a.x)*dx+(point.y-a.y)*dy)/length)) : 0;
    if (Math.hypot(point.x-a.x-dx*at,point.y-a.y-dy*at)<=tolerance) return true;
    if ((a.y>point.y)!==(b.y>point.y) && point.x<(b.x-a.x)*(point.y-a.y)/(b.y-a.y)+a.x) inside=!inside;
  }
  return inside && filled;
}

export function pdfAnnotationVertexHandles(vertices:Point[], options: {
  signal:AbortSignal;
  limit:Box;
  toPaper:(point:Point)=>Point;
  capturePageTransform:()=>((x:number,y:number)=>Point);
  label:(index:number)=>string;
  editable?:(index:number)=>boolean;
  commit:(geometry:number[])=>void;
  closed?:boolean;
  snap?:(point:Point)=>Point;
  measure?:(points:Point[])=>{text:string;valid:boolean};
}): HTMLElement {
  const root=element('div','pdf-annotation-vertices');
  const namespace='http://www.w3.org/2000/svg';
  const svg=document.createElementNS(namespace,'svg');
  const outline=document.createElementNS(namespace,(options.closed ?? vertices.length>2) ? 'polygon' : 'polyline');
  svg.setAttribute('viewBox','0 0 1000 1000');
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('aria-hidden','true');
  svg.append(outline);
  root.append(svg);
  const readout=options.measure && element('div','pdf-sketch-hint pdf-measurement-vertex-readout');
  if (readout) {
    readout.setAttribute('role','status');
    root.append(readout);
  }
  let active:AbortController|undefined;
  const grips=vertices.map((_,index)=>{
    if (options.editable && !options.editable(index)) return;
    const grip=button(options.label(index+1),()=>{},undefined,'pdf-annotation-vertex');
    grip.textContent='';
    grip.title=options.label(index+1);
    grip.dataset.pdfAnnotationVertex=String(index);
    grip.addEventListener('pointerdown',event=>begin(event,index,grip),{signal:options.signal});
    root.append(grip);
    return grip;
  });
  function paint(points:Point[], dragging=false): void {
    const visible=points.map(options.toPaper);
    outline.setAttribute('points',visible.map(({x,y})=>String(x*1000)+','+String(y*1000)).join(' '));
    root.toggleAttribute('data-dragging',dragging);
    if (readout) {
      readout.hidden=!dragging;
      if (dragging && options.measure) readout.textContent=options.measure(points).text;
    }
    for (const [index,{x,y}] of visible.entries()) {
      const grip=grips[index];
      if (!grip) continue;
      grip.style.left=x*100+'%';
      grip.style.top=y*100+'%';
    }
  }
  function begin(event:PointerEvent,index:number,grip:HTMLButtonElement): void {
    if (event.button!==0 || active || options.signal.aborted) return;
    event.preventDefault();
    event.stopPropagation();
    const drag=new AbortController();
    active=drag;
    const signal=AbortSignal.any([options.signal,drag.signal]);
    const [left,bottom,right,top]=options.limit;
    // An automatic refit during a gesture must not change the committed
    // point after the user has already seen its calibrated preview.
    const fromScreen=options.capturePageTransform();
    const first=fromScreen(event.clientX,event.clientY);
    const initial=itemAt(vertices, index);
    let moved=false;
    let cancelled=false;
    let draft=vertices;
    function move(next:PointerEvent):void {
      if (!moved && Math.hypot(next.clientX-event.clientX,next.clientY-event.clientY)<4) return;
      moved=true;
      const nextPoint=fromScreen(next.clientX,next.clientY);
      draft=[...vertices];
      draft[index]={
        x:Math.max(left,Math.min(right,initial.x+nextPoint.x-first.x)),
        y:Math.max(bottom,Math.min(top,initial.y+nextPoint.y-first.y)),
      };
      if (next.altKey && options.snap) draft[index]=options.snap(draft[index]);
      paint(draft,true);
    }
    grip.setPointerCapture(event.pointerId);
    grip.addEventListener('pointermove',next=>{ if (next.pointerId===event.pointerId && !cancelled) move(next) },{signal});
    grip.addEventListener('pointerup',next=>{
      if(next.pointerId!==event.pointerId) return;
      next.preventDefault();
      next.stopPropagation();
      if (!cancelled) move(next);
      drag.abort();
      if (!cancelled && moved && (!options.measure || options.measure(draft).valid)) options.commit(draft.flatMap(({x,y})=>[x,y]));
    },{signal});
    grip.addEventListener('lostpointercapture',()=>drag.abort(),{once:true,signal});
    grip.addEventListener('pointercancel',()=>drag.abort(),{once:true,signal});
    window.addEventListener('keydown',next=>{
      if (next.key!=='Escape' || next.isComposing) return;
      next.preventDefault();
      next.stopImmediatePropagation();
      cancelled=true;
      paint(vertices);
    },{capture:true,signal});
    signal.addEventListener('abort',()=>{
      active=undefined;
      if(grip.hasPointerCapture(event.pointerId)) grip.releasePointerCapture(event.pointerId);
      paint(vertices);
    },{once:true});
  }
  paint(vertices);
  return root;
}
