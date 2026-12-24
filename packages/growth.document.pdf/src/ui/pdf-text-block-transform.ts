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
import { element, icon } from '@mokrew/workbench/ui/elements';

type Point = { x: number; y: number };
type Box = [left: number, bottom: number, right: number, top: number];
type Handle = 'move' | 'start' | 'end' | 'top' | 'bottom' | 'rotate';

export type PdfTextBlockTransformChange = { dx?:number; dy?:number; width?:number; height?:number; scaleGlyphs?:boolean; rotationDelta?:number };
type TextPreview = {
  text: string;
  fontFamily?: string;
  fontSize?: number;
  fontWeight?: number;
  fontStyle?: 'normal' | 'italic';
  color?: string;
  opacity?: number;
  lineHeight?: number;
};
type Options = {
  surface:HTMLElement;
  block: { bounds:Box; canMove:boolean; canResize:boolean; canRotate:boolean; rotation:number; minimumHeight:number };
  toPaper: (x: number, y: number) => Point;
  fromScreen: (x: number, y: number) => Point;
  unit: number;
  displayUnit: ()=>'pt'|'mm';
  commit: (change: PdfTextBlockTransformChange) => Promise<void>;
  labels: { move:string; resizeStart:string; resizeEnd:string; resizeTop:string; resizeBottom:string; rotate:string;
    resizeHint:string; glyphScale:string; overflow:string };
  preview?: TextPreview;
  snapMove?: (bounds:Box)=>Point;
  clearGuides?: ()=>void;
  moving?: (box:Box,draft:boolean)=>string | undefined;
  signal?: AbortSignal;
};

const percent = (fraction: number) => `${fraction * 100}%`;

function moveOrResize(handle: Handle, bounds: Box, dx: number, dy: number, scaleGlyphs=false): PdfTextBlockTransformChange {
  if (handle === 'move') return { dx, dy };
  const mode=scaleGlyphs ? {scaleGlyphs:true} : {};
  if (handle==='top' || handle==='bottom') {
    const currentHeight=bounds[3]-bounds[1];
    const height=Math.max(1,currentHeight+(handle==='top' ? dy : -dy));
    return handle==='top' ? {dy:height-currentHeight,height,...mode} : {height,...mode};
  }
  const currentWidth = bounds[2] - bounds[0];
  const width = Math.max(1, currentWidth + (handle === 'end' ? dx : -dx));
  return handle === 'start' ? {dx:currentWidth-width,width,...mode} : {width,...mode};
}

function adjusted(bounds: Box, change: PdfTextBlockTransformChange): Box {
  const [left, bottom, right, top] = bounds;
  const x = change.dx ?? 0, y = change.dy ?? 0;
  return [left+x,top+y-(change.height??top-bottom),left+x+(change.width??right-left),top+y];
}

export function createPdfTextBlockTransform({ surface,block, toPaper, fromScreen, unit, displayUnit, commit, labels, preview, signal, snapMove, clearGuides, moving }: Options): HTMLDivElement {
  const listeners: AddEventListenerOptions = signal ? { signal } : {};
  const frame = element('div', 'pdf-text-block-transform');
  const outline = element('span', 'pdf-text-block-transform-outline');
  frame.append(outline);
  const turnOutline=document.createElementNS('http://www.w3.org/2000/svg','svg');
  turnOutline.classList.add('pdf-text-rotation-outline');
  turnOutline.setAttribute('viewBox','0 0 1000 1000');
  turnOutline.setAttribute('preserveAspectRatio','none');
  turnOutline.setAttribute('aria-hidden','true');
  const outlinePolygon=document.createElementNS('http://www.w3.org/2000/svg','polygon');
  turnOutline.append(outlinePolygon);
  const edge = block.canMove ? document.createElementNS('http://www.w3.org/2000/svg','polygon') : undefined;
  if (edge) {
    edge.classList.add('pdf-text-block-edge');
    turnOutline.append(edge);
    edge.addEventListener('pointerdown',event=>begin(event,'move',edge),listeners);
  }
  const hint=element('span','pdf-image-angle');
  const overlap=element('span','pdf-text-overlap-message');
  overlap.setAttribute('role','status');
  frame.append(turnOutline,hint,overlap);
  const ghost = preview?.text ? element('div','pdf-text-block-transform-ghost',preview.text) : undefined;
  if (ghost && preview) {
    ghost.hidden = true;
    ghost.setAttribute('aria-hidden','true');
    if (preview.fontFamily) ghost.style.fontFamily = preview.fontFamily;
    if (preview.fontWeight) ghost.style.fontWeight = String(preview.fontWeight);
    if (preview.fontStyle) ghost.style.fontStyle = preview.fontStyle;
    if (preview.color) ghost.style.color = preview.color;
    if (preview.opacity !== undefined) ghost.style.opacity = String(preview.opacity);
    frame.prepend(ghost);
  }
  let bounds = block.bounds;
  let pending = false;
  type PointerDrag = { id:number; target:Element; kind:Handle; screen:Point; source:Point; moved:boolean; cancelled:boolean };
  let drag: PointerDrag | undefined;
  let previewFrame:number|undefined;
  const handles = new Map<Handle, HTMLButtonElement>();
  function mark(button: HTMLElement, { x, y }: Point) {
    button.style.left = percent(x);
    button.style.top = percent(y);
  }
  function draw(box: Box, draft = false, rotation=0, scaleGlyphs=false) {
    const [left, bottom, right, top] = box;
    const centerX=(left+right)/2,centerY=(bottom+top)/2;
    const radians=rotation*Math.PI/180,c=Math.cos(radians),s=Math.sin(radians);
    const project=(x:number,y:number)=>toPaper(centerX+(x-centerX)*c-(y-centerY)*s,centerY+(x-centerX)*s+(y-centerY)*c);
    const corners = [project(left, bottom), project(left, top), project(right, bottom), project(right, top)] as const;
    const xs = corners.map(({ x }) => x), ys = corners.map(({ y }) => y);
    const minX = Math.min(...xs), minY = Math.min(...ys), maxX = Math.max(...xs), maxY = Math.max(...ys);
    mark(outline, {x:minX,y:minY});
    outline.style.width = percent(maxX - minX);
    outline.style.height = percent(maxY - minY);
    const notice=moving?.(box,draft);
    const overflow=draft && !scaleGlyphs && top-bottom<block.minimumHeight-.01;
    const message=overflow ? labels.overflow : notice;
    overlap.hidden=!message;
    if (message && overlap.textContent!==message) overlap.textContent=message;
    frame.toggleAttribute('data-pdf-text-overflow',overflow);
    mark(overlap,{x:minX,y:maxY});
    outline.hidden=rotation!==0;
    turnOutline.classList.toggle('pdf-text-rotation-visible',rotation!==0);
    const points=[0,1,3,2].map(index=>`${itemAt(corners, index).x*1000},${itemAt(corners, index).y*1000}`).join(' ');
    outlinePolygon.setAttribute('points',points);
    edge?.setAttribute('points',points);
    const w=surface.clientWidth,h=surface.clientHeight;
    const [, origin, , endTop] = corners;
    const topToBottom = Math.hypot((itemAt(corners, 0).x - origin.x) * w, (itemAt(corners, 0).y - origin.y) * h);
    const scale = topToBottom / Math.max(.001, top - bottom);
    const fontSize = preview?.fontSize && preview.fontSize > 0 ? preview.fontSize : 12;
    // The 8 px move edge can cover the first line of a tall multiline block
    // when the entire page is fitted to a narrow reading pane.
    const compact=!!w && !!h && ((maxY-minY)*h<23 || (maxX-minX)*w<40 || (!!preview && fontSize*scale<10));
    frame.toggleAttribute('data-pdf-compact-block',compact);
    const move = handles.get('move');
    const middle=(minX+maxX)/2;
    if (move) mark(move,compact ? {x:Math.max(16/w,middle-24/w),y:minY>16/h ? minY : maxY+16/h} : {x:middle,y:minY});
    const center = (bottom + top) / 2;
    const front = toPaper(left, center), back = toPaper(right, center);
    frame.classList.toggle('pdf-text-block-transform-vertical', Math.abs(front.y - back.y) > Math.abs(front.x - back.x));
    const start = handles.get('start'), end = handles.get('end');
    const outside=(at:Point)=>{
      if(!compact)return at;
      const center=project(centerX,centerY);
      const dx=at.x-center.x,dy=at.y-center.y;
      const distance=Math.hypot(dx*w,dy*h)||1;
      return {x:Math.min(1-6/w,Math.max(6/w,at.x+dx*6/distance)),y:Math.min(1-6/h,Math.max(6/h,at.y+dy*6/distance))};
    };
    if (start) mark(start, outside(front));
    if (end) mark(end, outside(back));
    const topHandle=handles.get('top'), bottomHandle=handles.get('bottom');
    if (topHandle) mark(topHandle,outside(project(centerX,top)));
    if (bottomHandle) mark(bottomHandle,outside(project(centerX,bottom)));
    const rotationHandle=handles.get('rotate');
    if (rotationHandle) {
      const topCenter=project(centerX,top);
      const center=project(centerX,centerY);
      const delta={x:topCenter.x-center.x,y:topCenter.y-center.y};
      const length=Math.hypot(delta.x,delta.y)||1;
      const at={x:Math.max(.025,Math.min(.975,topCenter.x+delta.x/length*.038)),
        y:Math.max(.025,Math.min(.975,topCenter.y+delta.y/length*.038))};
      if(compact){
        at.x=Math.min(1-12/w,middle+24/w);
        at.y=minY>32/h ? minY-20/h : maxY+20/h;
      }
      mark(rotationHandle,at);
      mark(hint,at);
    }
    hint.hidden=!draft || !drag?.moved || drag.cancelled;
    if (!hint.hidden) {
      const suffix=displayUnit();
      const measure=(value:number)=>Number((value*unit*(suffix==='mm'?25.4/72:1)).toFixed(1));
      if (drag?.kind==='rotate') hint.textContent=Number((block.rotation+rotation).toFixed(1))+'°';
      else {
        mark(hint,{x:minX,y:minY});
        hint.textContent=drag?.kind==='move' ? `X ${measure(left)} ${suffix} · Y ${measure(bottom)} ${suffix}`
          : `${measure(right-left)} × ${measure(top-bottom)} ${suffix}` + (scaleGlyphs ? ' · '+labels.glyphScale : '');
      }
    }
    if (!ghost || !preview) return;
    ghost.hidden = !draft;
    if (!draft) return;
    const alongX = (endTop.x - origin.x) * frame.clientWidth;
    const alongY = (endTop.y - origin.y) * frame.clientHeight;
    const sx=scaleGlyphs ? (right-left)/(bounds[2]-bounds[0]) : 1;
    const sy=scaleGlyphs ? (top-bottom)/(bounds[3]-bounds[1]) : 1;
    mark(ghost, origin);
    ghost.style.width = Math.hypot(alongX,alongY)/sx + 'px';
    ghost.style.minHeight = topToBottom/sy + 'px';
    ghost.style.transform = `rotate(${Math.atan2(alongY,alongX)}rad) scale(${sx},${sy})`;
    ghost.style.fontSize = fontSize * scale + 'px';
    ghost.style.lineHeight = (preview.lineHeight && preview.lineHeight > 0 ? preview.lineHeight : fontSize * 1.2) * scale + 'px';
  }

  function resetDrag() {
    const current = drag;
    drag = undefined;
    if (previewFrame!==undefined) cancelAnimationFrame(previewFrame);
    previewFrame=undefined;
    delete frame.dataset.pdfTextBlockDragging;
    clearGuides?.();
    if (current?.target.hasPointerCapture(current.id)) current.target.releasePointerCapture(current.id);
  }
  async function apply(change: PdfTextBlockTransformChange) {
    if (!frame.isConnected || signal?.aborted) return;
    const next = adjusted(bounds, change);
    if (!change.rotationDelta && next.every((value, index) => Math.abs(value - itemAt(bounds, index)) < .000001)) return;
    pending = true;
    frame.setAttribute('aria-busy', 'true');
    draw(next,true,change.rotationDelta,change.scaleGlyphs);
    try {
      await commit(change);
      bounds = next;
    } catch {
      // The dispatching view owns the error message and the validated snapshot.
    } finally {
      pending = false;
      frame.removeAttribute('aria-busy');
      draw(bounds);
    }
  }

  function gestureChange(kind:Handle, source:Point, end:Point, snap:boolean, free:boolean, scaleGlyphs:boolean): PdfTextBlockTransformChange {
    if (kind!=='rotate') {
      const dx=end.x-source.x,dy=end.y-source.y;
      const change=moveOrResize(kind,bounds,dx,dy,scaleGlyphs);
      if (kind==='move' && !free && !snap && snapMove) {
        const offset=snapMove(adjusted(bounds,change));
        return {dx:dx+offset.x,dy:dy+offset.y};
      }
      clearGuides?.();
      return change;
    }
    const [left,bottom,right,top]=bounds;
    const center={x:(left+right)/2,y:(bottom+top)/2};
    const angle=(p:Point)=>Math.atan2(p.y-center.y,p.x-center.x)*180/Math.PI;
    const raw=angle(end)-angle(source);
    const delta=((raw+540)%360)-180;
    return {rotationDelta:snap ? Math.round((block.rotation+delta)/15)*15-block.rotation : delta};
  }

  function begin(event:PointerEvent, kind:Handle, target:Element):void {
    if (event.button!==0 || pending || drag || signal?.aborted) return;
    event.preventDefault();
    event.stopPropagation();
    drag={id:event.pointerId,target,kind,screen:{x:event.clientX,y:event.clientY},source:fromScreen(event.clientX,event.clientY),
      moved:false,cancelled:false};
  }
  function cancel():void {
    resetDrag();
    draw(bounds);
  }
  const movedEnough = (current:PointerDrag,event:PointerEvent) => Math.hypot(event.clientX-current.screen.x,event.clientY-current.screen.y)>=4;
  window.addEventListener('pointermove',event=>{
    const current=drag;
    if (!current || current.id!==event.pointerId || current.cancelled) return;
    if (!current.moved) {
      if (!movedEnough(current,event)) return;
      current.moved=true;
      current.target.setPointerCapture(event.pointerId);
    }
    frame.dataset.pdfTextBlockDragging=current.kind;
    if (previewFrame!==undefined) cancelAnimationFrame(previewFrame);
    previewFrame=requestAnimationFrame(()=>{
      previewFrame=undefined;
      const end=fromScreen(event.clientX,event.clientY);
      const change=gestureChange(current.kind,current.source,end,event.shiftKey,event.altKey,event.ctrlKey||event.metaKey);
      draw(adjusted(bounds,change),true,change.rotationDelta,change.scaleGlyphs);
    });
  },{capture:true, ...listeners});
  window.addEventListener('pointerup',event=>{
    const current=drag;
    if (!current || current.id!==event.pointerId) return;
    event.stopPropagation();
    const moved=!current.cancelled && (current.moved || movedEnough(current,event));
    const end=moved ? fromScreen(event.clientX,event.clientY) : undefined;
    const change=end && gestureChange(current.kind,current.source,end,event.shiftKey,event.altKey,event.ctrlKey||event.metaKey);
    resetDrag();
    if (change) void apply(change);
  },{capture:true, ...listeners});
  window.addEventListener('pointercancel',event=>{ if (drag?.id===event.pointerId) cancel() },{capture:true, ...listeners});
  frame.addEventListener('lostpointercapture',event=>{
    if (drag?.id===event.pointerId && event.target===drag.target && !drag.target.hasPointerCapture(event.pointerId)) cancel();
  },listeners);

  function install(kind: Handle, label: string) {
    const button = element('button', 'pdf-text-block-transform-handle');
    button.type = 'button';
    button.dataset.pdfTextBlockHandle = kind;
    button.setAttribute('aria-label', label);
    button.title = kind==='move' || kind==='rotate' ? label : label+' · '+labels.resizeHint;
    if (kind==='rotate') button.append(icon('rotate-cw'));
    handles.set(kind, button);
    frame.append(button);
    button.addEventListener('pointerdown',event=>begin(event,kind,button),listeners);
    button.addEventListener('keydown', event => {
      if (pending || drag || signal?.aborted || !['ArrowLeft','ArrowRight','ArrowUp','ArrowDown'].includes(event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      const step = event.shiftKey ? 10 : 1;
      const dx = event.key === 'ArrowLeft' ? -step : event.key === 'ArrowRight' ? step : 0;
      const dy = event.key === 'ArrowUp' ? step : event.key === 'ArrowDown' ? -step : 0;
      void apply(kind==='rotate' ? {rotationDelta:dx||dy} : moveOrResize(kind,bounds,kind==='move'?dx:dx||dy,
        kind==='move'?dy:dy||dx,event.ctrlKey||event.metaKey));
    }, listeners);
    button.addEventListener('click', event => event.stopPropagation(), listeners);
  }

  window.addEventListener('keydown',event=>{
    if (!drag || event.key!=='Escape' || event.isComposing) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    drag.cancelled=true;
    if (previewFrame!==undefined) cancelAnimationFrame(previewFrame);
    previewFrame=undefined;
    delete frame.dataset.pdfTextBlockDragging;
    clearGuides?.();
    draw(bounds);
  },{capture:true, ...listeners});
  window.addEventListener('blur',()=>{ if (drag) cancel() },{...(signal !== undefined && { signal })});
  if (block.canMove) install('move', labels.move);
  if (block.canRotate) install('rotate',labels.rotate);
  if (block.canResize) {
    install('start', labels.resizeStart);
    install('end', labels.resizeEnd);
    install('top', labels.resizeTop);
    install('bottom', labels.resizeBottom);
  }
  signal?.addEventListener('abort', resetDrag, {once:true});
  if(signal) {
    const observer=new ResizeObserver(()=>{if(!drag)draw(bounds)});
    observer.observe(frame);
    signal.addEventListener('abort',()=>observer.disconnect(),{once:true});
  }
  draw(bounds);
  return frame;
}
