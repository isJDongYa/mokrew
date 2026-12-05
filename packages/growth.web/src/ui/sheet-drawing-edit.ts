import { button, element } from './dom.js';
import { numeric, object } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import type { Workbench } from './web.js';

export type DrawingBox = { x: number; y: number; width: number; height: number };
type Edge = 'left'|'right'|'top'|'bottom';
type Crop = Record<Edge,number>;
type Handles = { horizontal?: 'left'|'right'; vertical?: 'top'|'bottom' };
const handles = [
  { horizontal:'left',vertical:'top' }, { vertical:'top' }, { horizontal:'right',vertical:'top' },
  { horizontal:'left' }, { horizontal:'right' },
  { horizontal:'left',vertical:'bottom' }, { vertical:'bottom' }, { horizontal:'right',vertical:'bottom' },
] as const satisfies readonly Handles[];
const edges = ['left','top','right','bottom'] as const;
const clamp = (value: number, min: number, max: number) => Math.min(max,Math.max(min,value));

function drawingHandles(label: (zh: string,en: string) => string, mode: 'size'|'crop',
  bind: (control: HTMLButtonElement, edges: Handles) => void): HTMLElement {
  const frame = element('div','worksheet-drawing-handles');
  const translations = { left:'左',right:'右',top:'上',bottom:'下' };
  for (const direction of handles as readonly Handles[]) {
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
  rtl: boolean; limit: { width: number; height: number }; select(): void; active(): boolean;
  commit(box: DrawingBox, crop?: Crop): Promise<void>; signal: AbortSignal;
}): { startCrop(): void; stop(): void } {
  const label = (zh: string,en: string) => app.language.startsWith('zh') ? zh : en;
  const sign = options.rtl ? -1 : 1;
  let closeCrop: (() => void) | undefined;
  let cropping = false;
  let committing = false;
  let sizing: { pointer: number; from: {x:number;y:number}; handle?: Handles; scale: number; next: DrawingBox } | undefined;
  const show = (next: DrawingBox) => {
    node.style.transform = 'translate(' + ((next.x-box.x)*sign) + 'px,' + (next.y-box.y) + 'px)';
    node.style.width = next.width+'px';
    node.style.height = next.height+'px';
  };
  const position = (handle: Handles | undefined, x: number, y: number, proportional = false): DrawingBox => {
    if (!handle) return { ...box,x:clamp(box.x+x*sign,0,Math.max(0,options.limit.width-box.width)),
      y:clamp(box.y+y,0,Math.max(0,options.limit.height-box.height)) };
    const h = options.rtl ? handle.horizontal === 'left' ? 'right' : handle.horizontal === 'right' ? 'left' : undefined : handle.horizontal;
    const v = handle.vertical;
    const widthDelta = h ? x*sign*(h==='left' ? -1 : 1) : 0;
    const heightDelta = v ? y*(v==='top' ? -1 : 1) : 0;
    const ratio = 1 + (widthDelta*box.width + heightDelta*box.height) / (box.width**2 + box.height**2);
    const availableWidth = h === 'left' ? box.x+box.width : options.limit.width-box.x;
    const availableHeight = v === 'top' ? box.y+box.height : options.limit.height-box.y;
    const scale = proportional && h && v ? clamp(ratio,Math.max(20/box.width,20/box.height),
      Math.min(availableWidth/box.width,availableHeight/box.height)) : undefined;
    const width = scale === undefined ? h ? clamp(box.width+widthDelta,20,availableWidth) : box.width : box.width*scale;
    const height = scale === undefined ? v ? clamp(box.height+heightDelta,20,availableHeight) : box.height : box.height*scale;
    return { x:h==='left' ? box.x+box.width-width : box.x, y:v==='top' ? box.y+box.height-height : box.y, width,height };
  };
  function begin(event: PointerEvent, handle?: Handles): void {
    if (event.button !== 0 || cropping || sizing || committing) return;
    event.preventDefault();
    options.select();
    sizing = { pointer:event.pointerId,from:{x:event.clientX,y:event.clientY},handle,
      scale:node.getBoundingClientRect().width/Math.max(1,node.offsetWidth),next:box };
    node.setPointerCapture(event.pointerId);
  }
  node.addEventListener('pointerdown',event => {
    if (!(event.target as Element).closest('button,input,select,a,[data-sheet-crop-stage]')) begin(event);
  });
  node.addEventListener('pointermove',event => {
    const drag = sizing;
    if (!drag || event.pointerId !== drag.pointer) return;
    const x = event.clientX-drag.from.x, y = event.clientY-drag.from.y;
    if (Math.hypot(x,y) < 4 && drag.next === box) return;
    drag.next = position(drag.handle,x/drag.scale,y/drag.scale,event.shiftKey || drawing.kind==='image');
    node.dataset.drawingDrag = '';
    show(drag.next);
  });
  const finish = (event: PointerEvent, apply: boolean) => {
    if (event.pointerId !== sizing?.pointer) return;
    const {next} = sizing;
    sizing = undefined;
    delete node.dataset.drawingDrag;
    const changed = next.x !== box.x || next.y !== box.y || next.width !== box.width || next.height !== box.height;
    if (apply && changed) {
      committing = true;
      app.act(async () => {
        try { await options.commit(next) }
        finally { committing = false; if (node.isConnected) show(box) }
      });
    } else show(box);
  };
  node.addEventListener('pointerup',event => finish(event,true));
  node.addEventListener('pointercancel',event => finish(event,false));
  node.addEventListener('lostpointercapture',event => finish(event,false));
  node.addEventListener('keydown',event => {
    if (event.key !== 'Escape' || cropping) return;
    if (sizing) {
      const pointer = sizing.pointer;
      sizing = undefined;
      delete node.dataset.drawingDrag;
      show(box);
      if (node.hasPointerCapture(pointer)) node.releasePointerCapture(pointer);
      event.stopPropagation();
    }
  });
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
    const initial = Object.fromEntries(edges.map(edge=>[edge,numeric(saved[edge])])) as Crop;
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
    const source = original.cloneNode() as HTMLImageElement;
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
      const bounds = stage.getBoundingClientRect();
      if (!bounds.width || !bounds.height) return;
      const {horizontal:h,vertical:v} = direction;
      if (h) crop[h] = clamp(baseline[h]+(h==='left' ? x : -x)*wholeW/bounds.width,
        Math.min(0,initial[h]),1-crop[h==='left' ? 'right' : 'left']-.01);
      if (v) crop[v] = clamp(baseline[v]+(v==='top' ? y : -y)*wholeH/bounds.height,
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
      const x = clamp(box.x+box.width*(crop[side]-initial[side])/visibleW,0,Math.max(0,options.limit.width-width));
      const y = clamp(box.y+box.height*(crop.top-initial.top)/visibleH,0,Math.max(0,options.limit.height-height));
      app.act(() => options.commit({x,y,width,height},crop));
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
  options.signal.addEventListener('abort',() => closeCrop?.(),{once:true});
  return { startCrop,stop:() => closeCrop?.() };
}

function arrows(key: string, step: number) {
  switch (key) {
    case 'ArrowLeft': return { x:-step,y:0 };
    case 'ArrowRight': return { x:step,y:0 };
    case 'ArrowUp': return { x:0,y:-step };
    case 'ArrowDown': return { x:0,y:step };
  }
}
