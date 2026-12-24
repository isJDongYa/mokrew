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
import { omitUndefined, itemAt } from '@mokrew/contracts/field-values';
export type PdfDrawingMode = 'ink' | 'line' | 'arrow' | 'distance' | 'area' | 'perimeter' | 'redaction-area' | 'redaction-move' | 'zoom-area' | 'text-area'
  | 'ocr-area' | 'capture-area' | 'crop-area' | 'widget-area' | 'link-area' | 'annotation-point' | 'annotation-area' | 'annotation-batch' | 'image-point' | 'polygon' | 'cloud';
type Point = { x: number; y: number; pressure?:number };
export type PdfDrawing = { page: number; points: Point[] };
type Box = [number, number, number, number];
export type PdfDrawingSelection = { page: number; rect: Box };
export type PdfShapeStyle={color:number[];width:number;opacity:number;fillColor?:number[];borderStyle:'S'|'D'};
export type PdfShapePreview=PdfShapeStyle & {shape:'Square'|'Circle'};
export type PdfDrawingCalibration={unit:string;unitPerPoint:number};
type Target = { page: number; stage: HTMLElement; point: Point; bounds: Box; unit:number; scale:number; fromClient:(event:MouseEvent)=>Point;
  toPaper: (point: Point) => Point; snap?:(point:Point)=>Point };
type PointerPreview = { show: (target: Target, origin?:Point) => void; clear: () => void; resizable?:boolean };

export function pdfMeasuredPath(points:Point[],xScale:number,yScale=xScale) {
  let perimeter=0,signedArea=0;
  for (const [index,a] of points.entries()) {
    const previous=points[index-1];
    if (previous) perimeter+=Math.hypot((a.x-previous.x)*xScale,(a.y-previous.y)*yScale);
    const b=itemAt(points, (index+1)%points.length);
    signedArea+=a.x*b.y-b.x*a.y;
  }
  return {length:perimeter,area:Math.abs(signedArea)*xScale*yScale/2};
}

export function bindPdfAnnotationDrawing(viewport: HTMLElement, signal: AbortSignal, locate: (event: PointerEvent | MouseEvent) => Target | undefined,
  labels: { instructions:string; minimum:string; invalid:string; line:(length:number,angle:number)=>string;
    widget:(width:number,height:number,snapping:boolean)=>string;
    measurement:(values:{length:number;area?:number},calibration:PdfDrawingCalibration,message?:string)=>string }) {
  const namespace = 'http://www.w3.org/2000/svg';
  let work: { mode: PdfDrawingMode; finish: (drawing: PdfDrawing) => void; target?: Target; pointer?: number;
    points: Point[]; selection?: PdfDrawingSelection; origin?: Point; dragging?: boolean; ended?: (escaped:boolean) => void;
    preview?: PointerPreview; last?:Point; shape?:PdfShapePreview; calibration?:PdfDrawingCalibration } | undefined;
  const overlay = document.createElementNS(namespace, 'svg');
  overlay.classList.add('pdf-annotation-sketch');
  overlay.setAttribute('aria-hidden', 'true');
  overlay.setAttribute('viewBox', '0 0 1000 1000');
  overlay.setAttribute('preserveAspectRatio', 'none');
  const trace = document.createElementNS(namespace, 'polyline');
  const pen=document.createElementNS(namespace,'g');
  const pressureTraces=Array.from({length:7},()=>{
    const path=document.createElementNS(namespace,'path');
    path.classList.add('pdf-pressure-trace');pen.append(path);return path;
  });
  const ellipse=document.createElementNS(namespace,'ellipse');
  ellipse.dataset.pdfEllipsePreview='';
  const head=document.createElementNS(namespace,'polyline');
  head.dataset.pdfArrowHead='';
  const tail=document.createElementNS(namespace,'polyline');
  tail.dataset.pdfArrowHead='';
  const originDot=document.createElementNS(namespace,'circle');
  originDot.setAttribute('r','7');
  originDot.classList.add('pdf-sketch-origin');
  const hint=document.createElement('div');
  hint.className='pdf-sketch-hint';
  hint.setAttribute('role','status');
  overlay.append(trace,pen,ellipse,head,tail,originDot);
  const brush=document.createElement('div');
  brush.className='pdf-ink-brush-cursor';
  brush.setAttribute('aria-hidden','true');
  const inkWidth=2.25;
  function paintBrush(target:Target,pressure?:number):void {
    const point=target.toPaper(target.point);
    brush.style.left=point.x*100+'%';brush.style.top=point.y*100+'%';
    brush.style.inlineSize=Math.max(2,inkWidth*target.scale*(pressure===undefined ? 1 : .4+pressure))+'px';
    if (brush.parentElement!==target.stage) target.stage.append(brush);
  }
  function smoothInk(points:Point[]):Point[] {
    return points.map((point,index)=>{
      const before=points[index-1],after=points[index+1];
      return before && after ? {...point,x:.75*point.x+.125*(before.x+after.x),y:.75*point.y+.125*(before.y+after.y)} : point;
    });
  }
  const multiPoint=(mode:PdfDrawingMode)=>['area','perimeter','polygon','cloud'].includes(mode);
  const closedPolygon=multiPoint;
  const line=(mode:PdfDrawingMode)=>mode==='line'||mode==='arrow'||mode==='distance';
  function endPoint(point: Point,lockAngle=false): Point {
    const first = work?.points[0];
    const box = work?.selection?.rect;
    const bounds = work?.target?.bounds;
    if (!first || !bounds) return point;
    if (lockAngle && work && line(work.mode)) {
      const dx=point.x-first.x,dy=point.y-first.y;
      const angle=Math.round(Math.atan2(dy,dx)/(Math.PI/4))*(Math.PI/4);
      const x=Math.cos(angle),y=Math.sin(angle);
      const xLimit=x>.0001 ? (bounds[2]-first.x)/x : x<-.0001 ? (bounds[0]-first.x)/x : Infinity;
      const yLimit=y>.0001 ? (bounds[3]-first.y)/y : y<-.0001 ? (bounds[1]-first.y)/y : Infinity;
      const length=Math.min(Math.hypot(dx,dy),xLimit,yLimit);
      return {x:first.x+x*length,y:first.y+y*length};
    }
    if (lockAngle && work?.shape) {
      const dx=point.x-first.x,dy=point.y-first.y;
      const side=Math.min(Math.max(Math.abs(dx),Math.abs(dy)),dx<0 ? first.x-bounds[0] : bounds[2]-first.x,
        dy<0 ? first.y-bounds[1] : bounds[3]-first.y);
      return {x:first.x+(dx<0 ? -side : side),y:first.y+(dy<0 ? -side : side)};
    }
    if (lockAngle && work?.mode==='widget-area' && work.target) {
      const grid=6/work.target.unit;
      const snap=(value:number,origin:number,low:number,high:number)=>{
        const offset=Math.round((value-origin)/grid);
        return origin+Math.max(Math.ceil((low-origin)/grid),Math.min(Math.floor((high-origin)/grid),offset))*grid;
      };
      return {x:snap(point.x,first.x,bounds[0],bounds[2]),y:snap(point.y,first.y,bounds[1],bounds[3])};
    }
    if (!box) return point;
    return {
      x: first.x + Math.max(bounds[0] - box[0], Math.min(bounds[2] - box[2], point.x - first.x)),
      y: first.y + Math.max(bounds[1] - box[1], Math.min(bounds[3] - box[3], point.y - first.y)),
    };
  }
  function paint(points: Point[], closing=false, snapping=false) {
    if (!work?.target) return;
    const { target, mode } = work;
    let shape=mode==='ink' ? smoothInk(points) : closing && points.length>2 ? [...points,itemAt(points, 0)] : points;
    const first = points[0], last = points.at(-1);
    const rectangle = ['redaction-area','redaction-move','zoom-area','ocr-area','capture-area','text-area','crop-area','widget-area','link-area','annotation-area','annotation-batch'].includes(mode);
    if (rectangle && first && last) {
      const box = work?.selection?.rect;
      const dx = last.x - first.x, dy = last.y - first.y;
      const [x1, y1, x2, y2] = box ? [box[0] + dx, box[1] + dy, box[2] + dx, box[3] + dy]
        : [first.x, first.y, last.x, last.y];
      shape = [{ x: x1, y: y1 }, { x: x2, y: y1 }, { x: x2, y: y2 }, { x: x1, y: y2 }, { x: x1, y: y1 }];
    }
    trace.setAttribute('points', shape.map(point => {
      const { x, y } = target.toPaper(point);
      return `${1000 * x},${1000 * y}`;
    }).join(' '));
    const style=work?.shape;
    const pressure=mode==='ink' && shape.some(point=>point.pressure!==undefined);
    trace.style.display=style?.shape==='Circle' || pressure ? 'none' : '';
    pen.style.display=pressure ? '' : 'none';
    if (pressure) {
      const segments=pressureTraces.map<string[]>(()=>[]);
      for (let index=1;index<shape.length;index++) {
        const before=itemAt(shape, index-1),after=itemAt(shape, index);
        const level=Math.round(((before.pressure ?? .6)+(after.pressure ?? .6))*3);
        const a=target.toPaper(before),b=target.toPaper(after);
        itemAt(segments, level).push(`M${1000*a.x},${1000*a.y} L${1000*b.x},${1000*b.y}`);
      }
      for (const [level,path] of pressureTraces.entries()) {
        path.setAttribute('d',itemAt(segments, level).join(' '));
        path.style.strokeWidth=String(inkWidth*target.scale*(.4+level/6));
      }
    }
    ellipse.style.display=style?.shape==='Circle' ? '' : 'none';
    for (const targetShape of [trace,ellipse]) {
      const color=(rgb:number[])=>`rgb(${rgb.map(value=>value*255).join(' ')})`;
      targetShape.style.stroke=style ? color(style.color) : '';
      targetShape.style.strokeWidth=style ? String(style.width*target.scale) : mode==='ink' ? String(inkWidth*target.scale) : '';
      targetShape.style.opacity=style ? String(style.opacity) : '';
      targetShape.style.fill=style ? style.fillColor ? color(style.fillColor) : 'none' : '';
      targetShape.style.strokeDasharray=style?.borderStyle==='D' ? `${4*target.scale} ${3*target.scale}` : '';
    }
    if (style?.shape==='Circle' && first && last) {
      const a=target.toPaper(first),b=target.toPaper(last);
      ellipse.setAttribute('cx',String((a.x+b.x)*500));
      ellipse.setAttribute('cy',String((a.y+b.y)*500));
      ellipse.setAttribute('rx',String(Math.abs(a.x-b.x)*500));
      ellipse.setAttribute('ry',String(Math.abs(a.y-b.y)*500));
    }
    overlay.dataset.area = String(rectangle || closing && mode!=='perimeter');
    overlay.dataset.mode=mode;
    head.removeAttribute('points');
    tail.removeAttribute('points');
    if (line(mode) && first && last) {
      const dx=last.x-first.x,dy=last.y-first.y;
      hint.textContent=labels.line(Math.hypot(dx,dy)*target.unit,Math.atan2(dy,dx)*180/Math.PI);
      if (hint.parentElement!==target.stage) target.stage.append(hint);
      if (mode==='arrow' || mode==='distance') {
        const width=Math.max(1,target.stage.clientWidth),height=Math.max(1,target.stage.clientHeight);
        function arrow(element:SVGPolylineElement,from:Point,to:Point):void {
          const a=target.toPaper(from),b=target.toPaper(to);
          const angle=Math.atan2((b.y-a.y)*height,(b.x-a.x)*width);
          const ends=[angle-.52,angle+.52].map(arm=>({x:b.x-Math.cos(arm)*12/width,y:b.y-Math.sin(arm)*12/height}));
          element.setAttribute('points',[itemAt(ends, 0),b,itemAt(ends, 1)].map(point=>`${point.x*1000},${point.y*1000}`).join(' '));
        }
        arrow(head,first,last);
        if (mode==='distance') arrow(tail,last,first);
      }
    }
    if (closedPolygon(mode) && first) {
      const point=target.toPaper(first);
      originDot.setAttribute('cx',String(point.x*1000));
      originDot.setAttribute('cy',String(point.y*1000));
      if (hint.parentElement!==target.stage) target.stage.append(hint);
    }
    if (work?.calibration && first) {
      const {length,area}=pdfMeasuredPath(shape,work.calibration.unitPerPoint);
      hint.textContent=labels.measurement({length,...(mode==='area' && closing && area>0 ? {area} : {})},work.calibration,
        multiPoint(mode) ? labels.instructions : undefined);
    }
    if (mode==='widget-area' && first && last) {
      hint.textContent=labels.widget(Math.abs(last.x-first.x)*target.unit,Math.abs(last.y-first.y)*target.unit,snapping);
      overlay.toggleAttribute('data-pdf-placement-snapped',snapping);
      if (hint.parentElement!==target.stage) target.stage.append(hint);
    } else overlay.removeAttribute('data-pdf-placement-snapped');
    if (overlay.parentElement !== target.stage) target.stage.append(overlay);
  }
  const cancel=()=>end(false);
  function end(escaped:boolean) {
    const previous = work;
    work = undefined;
    if (previous?.pointer !== undefined && previous.target?.stage.hasPointerCapture(previous.pointer)) {
      previous.target.stage.releasePointerCapture(previous.pointer);
    }
    overlay.remove();
    brush.remove();
    hint.remove();
    previous?.preview?.clear();
    delete viewport.dataset.pdfDrawing;
    delete viewport.dataset.pdfImageResize;
    previous?.ended?.(escaped);
  }
  function finish() {
    const current = work;
    if (!current?.target) return cancel();
    const minimum = multiPoint(current.mode) ? 3 : ['text-area','annotation-point','image-point'].includes(current.mode) ? 1 : 2;
    const unique = new Set(current.points.map(point => `${point.x}:${point.y}`));
    if (unique.size < minimum) {
      if (closedPolygon(current.mode)) hint.textContent=labels.minimum;
      else cancel();
      return;
    }
    if (closedPolygon(current.mode)) {
      if (pdfMeasuredPath(current.points,1).area<.005) { hint.textContent=labels.invalid; return }
    }
    if (current.mode === 'redaction-area' || current.mode === 'zoom-area' || current.mode === 'ocr-area' || current.mode === 'capture-area' || current.mode === 'crop-area') {
      const [first, last] = current.points;
      if (!first || !last || Math.abs(last.x - first.x) < 1 || Math.abs(last.y - first.y) < 1) return cancel();
    }
    cancel();
    current.finish({page:current.target.page,points:current.mode==='ink' ? smoothInk(current.points) : current.mode==='perimeter'
      ? [...current.points,itemAt(current.points, 0)] : current.points});
  }
  function append(point: Point) {
    const last = work?.points.at(-1);
    if (work && work.points.length < 4096 && (!last || Math.hypot(last.x - point.x, last.y - point.y) >= .4)) work.points.push(point);
  }
  const penPressure=(event:PointerEvent)=>event.pointerType==='pen' && event.pressure>0 ? Math.min(1,event.pressure) : undefined;
  const inkPoint=(point:Point,event:PointerEvent):Point=>work?.mode==='ink' ? omitUndefined({...point,pressure:penPressure(event)}) : point;
  const stop = (event: Event) => { event.preventDefault(); event.stopImmediatePropagation() };
  function nearStart(target:Target,event:MouseEvent): boolean {
    const first=work?.points[0];
    if (!first) return false;
    const page=target.stage.getBoundingClientRect(),point=target.toPaper(first);
    return Math.hypot(page.left+point.x*page.width-event.clientX,page.top+point.y*page.height-event.clientY)<=9;
  }
  viewport.addEventListener('pointerdown', event => {
    if (!work || event.button !== 0) return;
    stop(event);
    if (work.pointer!==undefined && work.pointer!==event.pointerId) return;
    const target = locate(event);
    if (!target || work.target && work.target.stage !== target.stage) return;
    if (work.selection) {
      const [left, bottom, right, top] = work.selection.rect;
      const { x, y } = target.point;
      if (target.page !== work.selection.page || x < left || x > right || y < bottom || y > top) return;
    }
    work.target = target;
    if (closedPolygon(work.mode) && nearStart(target,event)) { finish(); return }
    if (!multiPoint(work.mode)) {
      work.points = [];
      work.pointer = event.pointerId;
      work.origin = { x:event.clientX, y:event.clientY };
      work.dragging = false;
      delete work.last;
    }
    append(work.calibration && event.altKey && target.snap ? target.snap(target.point) : inkPoint(target.point,event));
    if (multiPoint(work.mode)) {
      hint.textContent=labels.instructions;
      paint(work.points);
    }
  }, { capture: true, signal });
  function dragPoint(target:Target,event:PointerEvent) {
    // Fit-page can run between pointermove and pointerup as the protection
    // toolbar changes height. Keep the mark on the original paper coordinates.
    if (work?.target && (work.mode==='redaction-area' || work.mode==='redaction-move' || work.mode==='capture-area' || work.preview?.resizable)) {
      return work.target.fromClient(event);
    }
    return work?.calibration && event.altKey && target.snap ? target.snap(target.point) : target.point;
  }
  viewport.addEventListener('pointermove', event => {
    if (work?.mode==='ink') {
      const target=locate(event);
      if (target) paintBrush(target,penPressure(event));
      else brush.remove();
    }
    if (work?.preview && work.pointer === undefined) {
      const target = locate(event);
      if (target) work.preview.show(target);
      else work.preview.clear();
    }
    if (!work?.target || !multiPoint(work.mode) && work.pointer !== event.pointerId) return;
    const target = work.mode==='capture-area' ? work.target : locate(event);
    if (!target || target.page !== work.target.page) return;
    stop(event);
    if (work.origin && !work.dragging) {
      if (Math.hypot(event.clientX - work.origin.x, event.clientY - work.origin.y) < 4) return;
      work.dragging = true;
      try { work.target.stage.setPointerCapture(event.pointerId) } catch { /* A synthetic event has no active pointer. */ }
    }
    if (work.mode==='ink') {
      for (const sample of event.getCoalescedEvents?.() ?? []) {
        const detail=locate(sample);
        if (detail?.page===target.page) append(inkPoint(detail.point,sample));
      }
      append(inkPoint(target.point,event));
    }
    const point=dragPoint(target,event);
    work.last=point;
    if (work.preview?.resizable) {
      work.preview.show({...target,point},work.points[0]);
      return;
    }
    const closing=closedPolygon(work.mode) && work.points.length>=3 && nearStart(target,event);
    paint(work.mode === 'ink' || closing ? work.points : [...work.points, endPoint(point,event.shiftKey)],closing,event.shiftKey);
  }, { capture: true, signal });
  viewport.addEventListener('pointerup', event => {
    if (!work) return;
    stop(event);
    if (multiPoint(work.mode) || work.pointer !== event.pointerId) return;
    const target = work.mode==='capture-area' ? work.target : locate(event);
    const moved = work.origin && Math.hypot(event.clientX - work.origin.x, event.clientY - work.origin.y) >= 4;
    if (work.preview?.resizable && (!target || target.page!==work.target?.page)) return cancel();
    if ((work.dragging || moved) && target && target.page === work.target?.page) {
      append(endPoint(dragPoint(target,event),event.shiftKey));
    }
    finish();
  }, { capture: true, signal });
  viewport.addEventListener('pointercancel', event => { if (work?.pointer===event.pointerId) cancel() }, { signal });
  viewport.addEventListener('pointerleave', () => {work?.preview?.clear();brush.remove()}, { signal });
  viewport.addEventListener('scroll', () => work?.preview?.clear(), { signal, passive: true });
  viewport.addEventListener('lostpointercapture', event => { if (work?.pointer === event.pointerId) cancel() }, { signal });
  viewport.addEventListener('dblclick', event => {
    if (work && multiPoint(work.mode)) { stop(event); finish() }
  }, { capture: true, signal });
  const updateConstraint=(event:KeyboardEvent)=>{
    if (event.key==='Shift' && work?.dragging && work.last && (line(work.mode) || work.shape || work.mode==='widget-area')) {
      paint([...work.points,endPoint(work.last,event.shiftKey)],false,event.shiftKey);
    }
  };
  window.addEventListener('keydown',updateConstraint,{signal});
  window.addEventListener('keyup',updateConstraint,{signal});
  window.addEventListener('keydown', event => {
    if (!work || event.defaultPrevented || event.isComposing || event.target instanceof Element && event.target.closest('dialog[open],.menu')
      || event.key!=='Escape' && !(event.key==='Enter' && multiPoint(work.mode))
        && !(event.key==='Backspace' && closedPolygon(work.mode))) return;
    stop(event);
    if (event.key === 'Escape') end(true);
    else if (event.key==='Backspace') {
      work.points.pop();
      if (!work.points.length) { delete work.target; overlay.remove(); hint.remove() }
      else { hint.textContent=labels.instructions; paint(work.points) }
    } else finish();
  }, { capture: true, signal });
  signal.addEventListener('abort', cancel, { once: true });
  function start(mode: PdfDrawingMode, onFinish: (drawing: PdfDrawing) => void, selection?: PdfDrawingSelection, ended?: (escaped:boolean) => void,
    preview?: PointerPreview, shape?:PdfShapePreview, calibration?:PdfDrawingCalibration) {
    cancel();
    work = { mode, finish: onFinish, points: [], ...(selection !== undefined && { selection }), ...(ended !== undefined && { ended }), ...(preview !== undefined && { preview }), ...(shape !== undefined && { shape }),...(calibration !== undefined && { calibration }) };
    viewport.dataset.pdfDrawing = mode;
    if (preview?.resizable) viewport.dataset.pdfImageResize='';
    window.getSelection()?.removeAllRanges();
  }
  return Object.assign(start, { cancel });
}
