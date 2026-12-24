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
import { optionalField, numeric, object } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import type { Workbench } from '@mokrew/growth.web/ui/web';

export type DrawingBox = { x: number; y: number; width: number; height: number };
type Edge = 'left'|'right'|'top'|'bottom';
type Crop = Record<Edge,number>;
type Handles = { horizontal?: 'left'|'right'; vertical?: 'top'|'bottom' };
const handles: readonly Handles[] = [
  { horizontal:'left',vertical:'top' }, { vertical:'top' }, { horizontal:'right',vertical:'top' },
  { horizontal:'left' }, { horizontal:'right' },
  { horizontal:'left',vertical:'bottom' }, { vertical:'bottom' }, { horizontal:'right',vertical:'bottom' },
];
const edges = ['left','top','right','bottom'] as const;
const clamp = (value: number, min: number, max: number) => Math.min(max,Math.max(min,value));
const degrees = (value:number) => ((value%360)+360)%360;
function rotated(x:number,y:number,angle:number) {
  const rad = angle*Math.PI/180;
  return {x:x*Math.cos(rad)-y*Math.sin(rad),y:x*Math.sin(rad)+y*Math.cos(rad)};
}

function drawingHandles(label: (zh: string,en: string) => string, mode: 'size'|'crop',
  bind: (control: HTMLButtonElement, edges: Handles) => void): HTMLElement {
  const frame = element('div','worksheet-drawing-handles');
  const translations = { left:'左',right:'右',top:'上',bottom:'下' };
  for (const direction of handles) {
    const {horizontal,vertical} = direction;
    const zh = (vertical ? translations[vertical] : '') + (horizontal ? translations[horizontal] : '');
    const en = [vertical,horizontal].filter(Boolean).join(' ');
    const caption = mode === 'crop' ? label('裁剪'+zh+'边','Crop '+en) : label('调整'+zh+'边大小','Resize '+en);
    const grip = element('button','worksheet-drawing-handle');
    grip.type = 'button';
    grip.setAttribute('aria-label',caption);
    grip.dataset.x = horizontal ?? 'center';
    grip.dataset.y = vertical ?? 'center';
    bind(grip,direction);
    frame.append(grip);
  }
  return frame;
}

export function installSheetDrawingEditor(app: Workbench, node: HTMLElement, drawing: Fields, box: DrawingBox, options: {
  rtl: boolean; limit: { width: number; height: number }; select(): boolean; active(): boolean;
  commit(box: DrawingBox, crop?: Crop): Promise<void>; rotate?(rotation:number):Promise<void>; signal: AbortSignal;
  translate?:(x:number,y:number)=>void; overlay:HTMLElement; scale():number; snap(box:DrawingBox):DrawingBox; coordinates(box:DrawingBox):string;
}): { startCrop(): void; stop(): void } {
  const label = (zh: string,en: string) => app.language.startsWith('zh') ? zh : en;
  const sign = options.rtl ? -1 : 1;
  const rotation = degrees(numeric(drawing.rotation ?? object(object(drawing.tree).transform).rotation));
  let closeCrop: (() => void) | undefined;
  let cropping = false;
  let committing = false;
  type Gesture = { pointer: number; from: {x:number;y:number}; handle?: Handles; scale: number; next: DrawingBox;
    turn?:{x:number;y:number;initial:number;next:number}; outline?:HTMLElement; readout?:HTMLOutputElement;
    listeners: AbortController; frame: number; moved: boolean };
  let sizing: Gesture | undefined;
  const show = (next: DrawingBox,angle=rotation) => {
    node.style.transform = 'translate(' + ((next.x-box.x)*sign) + 'px,' + (next.y-box.y) + 'px) rotate('+angle+'deg)';
    node.style.width = next.width+'px';
    node.style.height = next.height+'px';
  };
  const placeSize = (width:number,height:number,shiftX:number,shiftY:number):DrawingBox => {
    const shift = rotated(shiftX,shiftY,rotation);
    return {x:clamp(box.x+(box.width-width)/2+shift.x*sign,0,Math.max(0,options.limit.width-width)),
      y:clamp(box.y+(box.height-height)/2+shift.y,0,Math.max(0,options.limit.height-height)),width,height};
  };
  const position = (handle: Handles | undefined, x: number, y: number, proportional = false): DrawingBox => {
    if (!handle) return { ...box,x:clamp(box.x+x*sign,0,Math.max(0,options.limit.width-box.width)),
      y:clamp(box.y+y,0,Math.max(0,options.limit.height-box.height)) };
    const h = options.rtl ? handle.horizontal === 'left' ? 'right' : handle.horizontal === 'right' ? 'left' : undefined : handle.horizontal;
    const v = handle.vertical;
    const local = rotated(x,y,-rotation);
    const widthDelta = h ? local.x*sign*(h==='left' ? -1 : 1) : 0;
    const heightDelta = v ? local.y*(v==='top' ? -1 : 1) : 0;
    const ratio = 1 + (widthDelta*box.width + heightDelta*box.height) / (box.width**2 + box.height**2);
    const availableWidth = h === 'left' ? box.x+box.width : options.limit.width-box.x;
    const availableHeight = v === 'top' ? box.y+box.height : options.limit.height-box.y;
    const scale = proportional && h && v ? clamp(ratio,Math.max(20/box.width,20/box.height),
      Math.min(availableWidth/box.width,availableHeight/box.height)) : undefined;
    const width = scale === undefined ? h ? clamp(box.width+widthDelta,20,availableWidth) : box.width : box.width*scale;
    const height = scale === undefined ? v ? clamp(box.height+heightDelta,20,availableHeight) : box.height : box.height*scale;
    return placeSize(width,height,h ? (width-box.width)/2*(h==='left' ? -sign : sign) : 0,
      v ? (height-box.height)/2*(v==='top' ? -1 : 1) : 0);
  };
  function begin(event: PointerEvent, handle?: Handles, rotate=false): void {
    if (event.button !== 0 || cropping || sizing || committing) return;
    event.preventDefault();
    if (!options.select()) return;
    const listeners = new AbortController();
    const bounds = node.getBoundingClientRect();
    const x = bounds.left+bounds.width/2, y = bounds.top+bounds.height/2;
    sizing = { pointer:event.pointerId,from:{x:event.clientX,y:event.clientY},...optionalField('handle', handle),scale:options.scale(),next:box,listeners,frame:0,moved:false,
      ...(rotate ? {turn:{x,y,initial:Math.atan2(event.clientY-y,event.clientX-x),next:rotation}} : {}) };
    window.addEventListener('pointermove',move,{signal:listeners.signal});
    window.addEventListener('pointerup',event=>finish(event,true),{signal:listeners.signal});
    window.addEventListener('pointercancel',event=>finish(event,false),{signal:listeners.signal});
    node.addEventListener('lostpointercapture',event=>finish(event,false),{signal:listeners.signal});
  }
  node.addEventListener('pointerdown',event => {
    if (event.target instanceof Element && !event.target.closest('button,input,select,a,[data-sheet-crop-stage],.worksheet-slicer-items,.worksheet-timeline-controls')) begin(event);
  });
  function project(drag: Gesture, event: PointerEvent): boolean {
    const x = event.clientX-drag.from.x, y = event.clientY-drag.from.y;
    if (!drag.moved && Math.hypot(x,y)<4) return false;
    drag.moved = true;
    if (drag.turn) {
      const angle = rotation+(Math.atan2(event.clientY-drag.turn.y,event.clientX-drag.turn.x)-drag.turn.initial)*180/Math.PI;
      const step = event.shiftKey ? 15 : 1;
      drag.turn.next = degrees(Math.round(angle/step)*step);
    } else {
      const next = position(drag.handle,x/drag.scale,y/drag.scale,event.shiftKey || drawing.kind==='image');
      drag.next = event.altKey && !drag.handle ? options.snap(next) : next;
    }
    return true;
  }
  function showGesture(drag:Gesture,event:PointerEvent):void {
    const overlay = options.overlay;
    const root = overlay.getBoundingClientRect(), scale = root.width/Math.max(1,overlay.offsetWidth) || 1;
    if (!drag.outline) {
      const original = node.getBoundingClientRect();
      drag.outline = element('div','worksheet-drawing-origin');
      drag.outline.setAttribute('aria-hidden','true');
      Object.assign(drag.outline.style,{left:(original.left-root.left)/scale+'px',top:(original.top-root.top)/scale+'px',
        width:original.width/scale+'px',height:original.height/scale+'px'});
      drag.readout = element('output','worksheet-resize-readout worksheet-drawing-readout');
      overlay.append(drag.outline,drag.readout);
    }
    const output = drag.readout;
    if (!output) return;
    const format = new Intl.NumberFormat(app.language,{maximumFractionDigits:1});
    output.value = drag.turn ? format.format(drag.turn.next)+'°' : drag.handle
      ? format.format(drag.next.width)+' × '+format.format(drag.next.height)+label(' 像素',' px') : options.coordinates(drag.next);
    const x = (event.clientX-root.left)/scale, y = (event.clientY-root.top)/scale;
    const nearRight = x+output.offsetWidth+18>overlay.clientWidth;
    const nearBottom = y+output.offsetHeight+18>overlay.clientHeight;
    output.toggleAttribute('data-flipped',nearRight || nearBottom);
    output.style.left = Math.max(0,nearRight ? x-output.offsetWidth-12 : x+12)+'px';
    output.style.top = Math.max(0,nearBottom ? y-output.offsetHeight-12 : y+12)+'px';
  }
  function move(event: PointerEvent): void {
    const drag = sizing;
    if (!drag || event.pointerId !== drag.pointer || !(event.buttons&1) || !project(drag,event)) return;
    if (!node.hasPointerCapture(drag.pointer)) node.setPointerCapture(drag.pointer);
    node.dataset.drawingDrag = drag.turn ? 'rotation' : drag.handle ? 'resize' : 'move';
    showGesture(drag,event);
    if (!drag.frame) drag.frame = requestAnimationFrame(()=>{
      drag.frame = 0;
      show(drag.next,drag.turn?.next);
      if(!drag.turn&&!drag.handle)options.translate?.((drag.next.x-box.x)*sign,drag.next.y-box.y);
    });
  }
  function release(drag: Gesture): void {
    sizing = undefined;
    drag.listeners.abort();
    cancelAnimationFrame(drag.frame);
    drag.outline?.remove();
    drag.readout?.remove();
    delete node.dataset.drawingDrag;
    options.translate?.(0,0);
    if (node.hasPointerCapture(drag.pointer)) node.releasePointerCapture(drag.pointer);
  }
  function finish(event: PointerEvent, apply: boolean): void {
    if (!sizing || event.pointerId !== sizing.pointer) return;
    if (apply) project(sizing,event);
    const {next,turn} = sizing;
    release(sizing);
    const changed = turn ? turn.next!==rotation : next.x !== box.x || next.y !== box.y || next.width !== box.width || next.height !== box.height;
    if (apply && changed) {
      show(next,turn?.next);
      committing = true;
      app.act(async () => {
        try { if (turn) await options.rotate?.(turn.next); else await options.commit(next) }
        finally { committing = false; if (node.isConnected) show(box) }
      });
    } else show(box);
  }
  node.addEventListener('keydown',event => {
    if (event.key !== 'Escape' || cropping || !sizing) return;
    release(sizing);
    show(box);
    event.preventDefault();
    event.stopPropagation();
  });
  if (options.rotate) {
    const handle = button(label('旋转对象','Rotate object'),()=>{},'rotate-cw','worksheet-drawing-rotate');
    handle.setAttribute('aria-description',rotation+'°');
    handle.addEventListener('pointerdown',event=>{event.stopPropagation(); begin(event,undefined,true)});
    handle.addEventListener('keydown',event=>{
      if (!['ArrowLeft','ArrowRight'].includes(event.key)) return;
      event.preventDefault();
      event.stopPropagation();
      const delta = (event.key==='ArrowLeft' ? -1 : 1)*(event.shiftKey ? 15 : 1);
      app.act(()=>options.rotate?.(degrees(rotation+delta)));
    });
    node.append(handle);
  }
  const sizeHandles = drawingHandles(label,'size',(control,direction) => {
    control.addEventListener('pointerdown',event => { event.stopPropagation(); begin(event,direction) });
    control.addEventListener('keydown', event => {
      const delta = arrows(event.key,event.shiftKey ? 10 : 2);
      if (!delta) return;
      event.preventDefault();
      event.stopPropagation();
      app.act(() => options.commit(position(direction,delta.x,delta.y,drawing.kind === 'image')));
    });
  });
  node.append(sizeHandles);

  function startCrop(): void {
    const original = node.querySelector('img');
    if (drawing.kind !== 'image' || !original?.naturalWidth || cropping || committing || !options.active()) return;
    const saved = object(drawing.crop);
    const initial: Crop = {left: numeric(saved.left), top: numeric(saved.top), right: numeric(saved.right), bottom: numeric(saved.bottom)};
    const visibleW = 1-initial.left-initial.right, visibleH = 1-initial.top-initial.bottom;
    if (visibleW <= 0 || visibleH <= 0) return;
    cropping = true;
    node.dataset.sheetCropping = '';
    const stage = element('div','worksheet-crop-stage');
    stage.dataset.sheetCropStage = '';
    stage.dir = 'ltr';
    const minX = Math.min(0,initial.left), minY = Math.min(0,initial.top);
    const maxX = Math.max(1,1-initial.right), maxY = Math.max(1,1-initial.bottom);
    const wholeW = maxX-minX, wholeH = maxY-minY;
    Object.assign(stage.style,{
      left:100*(minX-initial.left)/visibleW+'%',top:100*(minY-initial.top)/visibleH+'%',
      width:100*wholeW/visibleW+'%',height:100*wholeH/visibleH+'%',
    });
    const source = original.cloneNode();
    if (!(source instanceof HTMLImageElement)) return;
    source.removeAttribute('style');
    source.alt = '';
    source.draggable = false;
    Object.assign(source.style,{left:100*(-minX)/wholeW+'%',top:100*(-minY)/wholeH+'%',
      width:100/wholeW+'%',height:100/wholeH+'%'});
    const frame = element('div','worksheet-crop-frame');
    let crop = { ...initial };
    const render = () => Object.assign(frame.style,{
      left:100*(crop.left-minX)/wholeW+'%',top:100*(crop.top-minY)/wholeH+'%',
      width:100*(1-crop.left-crop.right)/wholeW+'%',height:100*(1-crop.top-crop.bottom)/wholeH+'%',
    });
    function adjust(direction: Handles, baseline: Crop, x: number, y: number): void {
      const width = stage.offsetWidth*options.scale(),height = stage.offsetHeight*options.scale();
      if (!width || !height) return;
      const local = rotated(x,y,-rotation);
      const {horizontal:h,vertical:v} = direction;
      if (h) crop[h] = clamp(baseline[h]+(h==='left' ? local.x : -local.x)*wholeW/width,
        Math.min(0,initial[h]),1-crop[h==='left' ? 'right' : 'left']-.01);
      if (v) crop[v] = clamp(baseline[v]+(v==='top' ? local.y : -local.y)*wholeH/height,
        Math.min(0,initial[v]),1-crop[v==='top' ? 'bottom' : 'top']-.01);
      render();
    }
    frame.append(drawingHandles(label,'crop',(control,direction) => {
      let start: { pointer: number; x: number; y: number; crop: Crop } | undefined;
      control.addEventListener('pointerdown',event => {
        if (event.button !== 0) return;
        event.preventDefault();
        event.stopPropagation();
        start = { pointer:event.pointerId,x:event.clientX,y:event.clientY,crop:{...crop} };
        control.setPointerCapture(event.pointerId);
      });
      control.addEventListener('pointermove',event => {
        if (start?.pointer === event.pointerId) adjust(direction,start.crop,event.clientX-start.x,event.clientY-start.y);
      });
      control.addEventListener('pointerup',event => {
        if (start?.pointer === event.pointerId) {
          adjust(direction,start.crop,event.clientX-start.x,event.clientY-start.y);
          start = undefined;
        }
      });
      control.addEventListener('lostpointercapture',() => { if (start) { crop=start.crop; start=undefined; render() } });
      control.addEventListener('keydown',event => {
        const delta = arrows(event.key,event.shiftKey ? 10 : 2);
        if (!delta) return;
        event.preventDefault();
        adjust(direction,{...crop},delta.x,delta.y);
      });
    }));
    stage.append(source,frame);
    node.append(stage);
    render();

    const panel = element('div','worksheet-quick-format worksheet-crop-actions');
    const apply = () => {
      closeCrop?.();
      if (edges.every(edge => Math.abs(crop[edge]-initial[edge]) < .00001)) return;
      const side = options.rtl ? 'right' : 'left';
      const width = box.width*(1-crop.left-crop.right)/visibleW;
      const height = box.height*(1-crop.top-crop.bottom)/visibleH;
      const offsetX = box.width*(crop[side]-initial[side])/visibleW+(width-box.width)/2;
      const offsetY = box.height*(crop.top-initial.top)/visibleH+(height-box.height)/2;
      app.act(() => options.commit(placeSize(width,height,offsetX*sign,offsetY),crop));
    };
    panel.setAttribute('role','toolbar');
    panel.setAttribute('aria-label',label('图片裁剪','Picture crop'));
    panel.append(button(label('应用裁剪','Apply crop'),apply,'check','primary-button'),
      button(label('取消裁剪','Cancel crop'),() => closeCrop?.(),undefined,'flat-button'));
    closeCrop = app.popups.toolbar(() => node.isConnected && options.active() ? node.getBoundingClientRect() : undefined,panel,() => {
      stage.remove();
      delete node.dataset.sheetCropping;
      cropping = false;
      closeCrop = undefined;
    },node);
    stage.addEventListener('keydown',event => {
      if (event.key === 'Enter' && !event.isComposing) { event.preventDefault(); apply() }
    });
    stage.querySelector<HTMLElement>('button')?.focus({preventScroll:true});
  }
  function stop(): void {
    closeCrop?.();
    if (!sizing) return;
    release(sizing);
    show(box);
  }
  options.signal.addEventListener('abort',stop,{once:true});
  return { startCrop,stop };
}

function arrows(key: string, step: number) {
  switch (key) {
    case 'ArrowLeft': return { x:-step,y:0 };
    case 'ArrowRight': return { x:step,y:0 };
    case 'ArrowUp': return { x:0,y:-step };
    case 'ArrowDown': return { x:0,y:step };
  }
  return undefined;
}
