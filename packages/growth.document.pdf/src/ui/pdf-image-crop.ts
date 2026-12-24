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
import { type PdfImageCrop, type PdfPlacement } from './pdf-edit.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numbers, itemAt, numeric, object } from '@mokrew/contracts/field-values';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { Fields } from '@mokrew/contracts/field-values';

const svg='http://www.w3.org/2000/svg';
type Point={x:number;y:number};
type Box=[number,number,number,number];
const grips=[[0,0],[.5,0],[1,0],[1,.5],[1,1],[.5,1],[0,1],[0,.5]] as const;
const clamp=(value:number,min:number,max:number)=>Math.max(min,Math.min(max,value));
const boxPoints=([l,b,r,t]:Box)=>[{x:l,y:t},{x:r,y:t},{x:r,y:b},{x:l,y:b}];

export function mountPdfImageCrop(options:{image:Fields;bitmap:string;surface:HTMLElement;viewport:HTMLElement;unit:number;
  signal:AbortSignal;toPaper:(point:Point)=>Point;fromScreen:(x:number,y:number)=>Point;
  local:(label:Caption)=>string;apply:(crop:PdfImageCrop,move?:PdfPlacement)=>Promise<void>;finished:()=>void}) {
  const {image,surface,viewport,local}=options;
  const transform=image.transform;
  if (!numbers(transform) || transform.length!==6 || !options.bitmap) return;
  const matrix=new DOMMatrix(transform),inverse=matrix.inverse();
  if (!Number.isFinite(inverse.a)) return;
  const placement=object(image.editablePlacement);
  const original=object(image.editableCrop);
  const initial:Box=[numeric(original.left),numeric(original.bottom),1-numeric(original.right),1-numeric(original.top)];
  if (initial[2]<=initial[0] || initial[3]<=initial[1]) return;
  let bounds:Box=[...initial],offset:Point={x:0,y:0};
  const controller=new AbortController(),signal=AbortSignal.any([controller.signal,options.signal]);
  const frame=element('div','pdf-image-crop-editor');
  const drawing=document.createElementNS(svg,'svg');
  drawing.setAttribute('viewBox','0 0 1000 1000');
  drawing.setAttribute('preserveAspectRatio','none');
  drawing.setAttribute('aria-hidden','true');
  const bitmap=document.createElementNS(svg,'image');
  bitmap.setAttribute('href',options.bitmap);
  bitmap.setAttribute('width','1');
  bitmap.setAttribute('height','1');
  bitmap.setAttribute('preserveAspectRatio','none');
  const shade=document.createElementNS(svg,'path');
  const originalEdge=document.createElementNS(svg,'polygon');
  originalEdge.classList.add('pdf-image-crop-original');
  const croppedEdge=document.createElementNS(svg,'polygon');
  croppedEdge.classList.add('pdf-image-crop-window');
  drawing.append(bitmap,shade,originalEdge,croppedEdge);
  frame.append(drawing);
  const tools=element('div','pdf-image-crop-actions');
  const size=element('span','');
  size.setAttribute('role','status');
  const cancel=button(local(['取消图片裁剪','Cancel image crop']),()=>close(),'x');
  const confirm=button(local(['应用图片裁剪','Apply image crop']),()=>void save(),'check');
  tools.append(size,cancel,confirm);
  let applying=false;
  const handles=grips.map(([u,v],index)=>{
    const label=local(itemAt([
      ['裁剪左下角','Crop from the bottom left'],['裁剪下边','Crop from the bottom'],['裁剪右下角','Crop from the bottom right'],
      ['裁剪右边','Crop from the right'],['裁剪右上角','Crop from the top right'],['裁剪上边','Crop from the top'],
      ['裁剪左上角','Crop from the top left'],['裁剪左边','Crop from the left'],
    ] as const,index));
    const handle=button(label,()=>{},undefined,'pdf-image-crop-grip');
    handle.textContent='';
    handle.dataset.pdfCropGrip=u+','+v;
    handle.dataset.hint=label;
    handle.addEventListener('pointerdown',event=>begin(event,{x:u,y:v}),{signal});
    handle.addEventListener('keydown',event=>{
      if (!['ArrowLeft','ArrowRight','ArrowUp','ArrowDown'].includes(event.key) || applying) return;
      event.preventDefault();
      change(bounds,offset,{x:event.key==='ArrowLeft'?-.01:event.key==='ArrowRight'?.01:0,
        y:event.key==='ArrowUp'?.01:event.key==='ArrowDown'?-.01:0},{x:u,y:v});
    },{signal});
    frame.append(handle);
    return handle;
  });
  function close():void { controller.abort() }
  async function save():Promise<void> {
    if (applying || signal.aborted) return;
    if (bounds.every((value,index)=>Math.abs(value-itemAt(initial, index))<1e-7) && !offset.x && !offset.y) {close();return}
    applying=confirm.disabled=cancel.disabled=true;
    const [l,b,r,t]=bounds;
    const crop={left:Math.max(0,l-offset.x),bottom:Math.max(0,b-offset.y),right:Math.max(0,1-r+offset.x),top:Math.max(0,1-t+offset.y)};
    const rotation=numeric(placement.rotation)*Math.PI/180;
    const second=rotation-numeric(placement.skewX)*Math.PI/180;
    const width=numeric(placement.width),height=numeric(placement.height);
    const horizontal=width*offset.x*(placement.flipX===true ? -1 : 1);
    const vertical=height*offset.y;
    const move=offset.x || offset.y ? {...placement,width,height,x:numeric(placement.x)+Math.cos(rotation)*horizontal-Math.sin(second)*vertical,
      y:numeric(placement.y)+Math.sin(rotation)*horizontal+Math.cos(second)*vertical} : undefined;
    try { await options.apply(crop,move);close() }
    catch (error) {
      applying=confirm.disabled=cancel.disabled=false;
      size.textContent=error instanceof Error ? error.message : String(error);
    }
  }
  function paper(point:Point):Point { return options.toPaper(matrix.transformPoint(point)) }
  function paint():void {
    const outer=boxPoints([offset.x,offset.y,offset.x+1,offset.y+1]).map(paper);
    const inner=boxPoints(bounds).map(paper);
    const line=(points:Point[])=>points.map(point=>`${point.x*1000},${point.y*1000}`).join(' ');
    const [a,b,,d]=outer;
    if(!a||!b||!d)return;
    const coefficients=[b.x-a.x,b.y-a.y,d.x-a.x,d.y-a.y,a.x,a.y].map(value=>1000*value);
    bitmap.setAttribute('transform',`matrix(${coefficients.join(' ')})`);
    originalEdge.setAttribute('points',line(outer));
    croppedEdge.setAttribute('points',line(inner));
    shade.setAttribute('d',`M${line(outer)}Z M${line(inner)}Z`);
    const [left,bottom,right,top]=bounds;
    for (const [index,[u,v]] of grips.entries()) {
      const point=paper({x:left+(right-left)*u,y:bottom+(top-bottom)*v});
      itemAt(handles, index).style.left=point.x*100+'%';
      itemAt(handles, index).style.top=point.y*100+'%';
    }
    const width=(right-left)*Math.hypot(matrix.a,matrix.b)*options.unit;
    const height=(top-bottom)*Math.hypot(matrix.c,matrix.d)*options.unit;
    size.textContent=`${Number(width.toFixed(1))} × ${Number(height.toFixed(1))} pt`;
  }
  function change(previous:Box,originalOffset:Point,delta:Point,grip?:Point):void {
    const [l,b,r,t]=previous;
    if (!grip) {
      offset={x:clamp(originalOffset.x+delta.x,r-1,l),y:clamp(originalOffset.y+delta.y,t-1,b)};
    } else {
      const gap=.01;
      bounds=[grip.x===0 ? clamp(l+delta.x,offset.x,r-gap) : l,grip.y===0 ? clamp(b+delta.y,offset.y,t-gap) : b,
        grip.x===1 ? clamp(r+delta.x,l+gap,offset.x+1) : r,grip.y===1 ? clamp(t+delta.y,b+gap,offset.y+1) : t];
    }
    paint();
  }
  function begin(event:PointerEvent,grip?:Point):void {
    if (event.button!==0 || applying || !(event.currentTarget instanceof Element)) return;
    event.preventDefault();
    event.stopPropagation();
    const target=event.currentTarget, pointer=event.pointerId;
    const initialBounds:Box=[...bounds], initialOffset=offset;
    const point=(x:number,y:number)=>inverse.transformPoint(options.fromScreen(x,y));
    const start=point(event.clientX,event.clientY);
    const capture=new AbortController(),gesture=AbortSignal.any([signal,capture.signal]);
    target.setPointerCapture(pointer);
    target.addEventListener('pointermove',move=>{
      if (!(move instanceof PointerEvent) || move.pointerId!==pointer) return;
      const next=point(move.clientX,move.clientY);
      change(initialBounds,initialOffset,{x:next.x-start.x,y:next.y-start.y},grip);
    },{signal:gesture});
    target.addEventListener('pointerup',()=>capture.abort(),{once:true,signal:gesture});
    for (const event of ['pointercancel','lostpointercapture']) target.addEventListener(event,()=>{
      bounds=initialBounds;offset=initialOffset;paint();capture.abort();
    },{once:true,signal:gesture});
  }
  croppedEdge.addEventListener('pointerdown',event=>begin(event),{signal});
  window.addEventListener('keydown',event=>{
    if (event.key!=='Escape' || event.isComposing || applying) return;
    event.preventDefault();event.stopImmediatePropagation();close();
  },{capture:true,signal});
  const position=()=>{
    const rect=viewport.getBoundingClientRect();
    tools.style.left=rect.left+rect.width/2+'px';
    tools.style.top=rect.top+6+'px';
  };
  const resize=new ResizeObserver(position);
  resize.observe(viewport);
  window.addEventListener('resize',position,{signal});
  signal.addEventListener('abort',()=>{
    resize.disconnect();frame.remove();tools.remove();options.finished();
  },{once:true});
  surface.append(frame);
  viewport.append(tools);
  paint();position();confirm.focus({preventScroll:true});
  return {close,frame,tools};
}
