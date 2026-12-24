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
import { motionAxes, parseMotionPath } from './slide-motion-coordinates.js';
import type { MotionAxes, MotionSegment as Segment } from './slide-motion-coordinates.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel } from '@mokrew/workbench/ui/values';
import type { Caption } from '@mokrew/workbench/ui/values';
import { slideGestureReadout } from './slide-canvas-coordinates.js';
import { trackPointer } from '@mokrew/workbench/ui/pointer-gesture';
import type { Workbench } from '@mokrew/growth.web/ui/web';

const svgNamespace = 'http://www.w3.org/2000/svg';
type Point = { x: number; y: number };
const serialize = (segments: Segment[]): string => segments.map(segment =>
  [segment.command, ...segment.points.flatMap(point => [point.x, point.y])].join(' ')).join(' ');
const coordinate = (value: number): number => Number(Math.max(-10, Math.min(10, value)).toFixed(6));

export function mountSlideMotionPath(app: Workbench, surface: HTMLElement, target: HTMLElement, source: string,
  effect: MotionAxes, signal: AbortSignal, commit: (path: string, handle: string) => void): HTMLElement | undefined {
  const parsed = parseMotionPath(source);
  if (!parsed?.length || signal.aborted) return;
  const segments = parsed;
  const axes = motionAxes(surface, target, effect);
  for (const part of segments) part.points = part.points.map(axes.toOverlay);
  const encode = () => serialize(segments.map(part => ({ ...part, points: part.points.map(axes.fromOverlay) }))) + ' E';
  const overlay = element('div', 'office-slide-motion-path');
  const svg = document.createElementNS(svgNamespace, 'svg');
  svg.setAttribute('viewBox', '0 0 1 1');
  svg.setAttribute('preserveAspectRatio', 'none');
  svg.setAttribute('aria-hidden', 'true');
  const trace = document.createElementNS(svgNamespace, 'path');
  trace.classList.add('office-slide-motion-trace');
  svg.append(trace);
  const ghost = element('div', 'office-slide-motion-ghost');
  ghost.setAttribute('aria-hidden', 'true');
  const arrow=element('span','office-motion-direction');
  arrow.setAttribute('aria-hidden','true');
  overlay.append(svg,ghost,arrow);
  const origin = () => {
    const frame = surface.getBoundingClientRect();
    const box = target.getBoundingClientRect();
    const width = box.width / (frame.width || 1), height = box.height / (frame.height || 1);
    const left = (box.left - frame.left) / (frame.width || 1), top = (box.top - frame.top) / (frame.height || 1);
    return { x: left + width / 2, y: top + height / 2, width, height };
  };
  const place = (node: HTMLElement, x: number, y: number) => {
    node.style.left = x * 100 + '%';
    node.style.top = y * 100 + '%';
  };
  const captions = {
    start: ['路径起点', 'Motion path start'], end: ['路径终点', 'Motion path end'],
    closed: ['闭合路径起终点', 'Closed motion path start and end'],
    vertex: ['路径顶点', 'Motion path vertex'], control: ['曲线控制点', 'Curve control point'],
  } satisfies Record<string, Caption>;
  const last = itemAt(segments, segments.length - 1);
  const end = last.command === 'Z' ? segments.findLast(segment => segment.command === 'M') : last;
  const handles: { point: Point; node: HTMLButtonElement }[] = [];
  const tangents: { first: Point; last: Point; line: SVGLineElement }[] = [];
  const readout = slideGestureReadout(surface);

  function paint(): void {
    const anchor = origin();
    trace.setAttribute('d', serialize(segments));
    trace.setAttribute('transform', `translate(${anchor.x} ${anchor.y})`);
    const finish = trace.getPointAtLength(trace.getTotalLength());
    const length=trace.getTotalLength();
    const at=length*.72;
    const point=trace.getPointAtLength(at),before=trace.getPointAtLength(Math.max(0,at-.002));
    place(arrow,anchor.x+point.x,anchor.y+point.y);
    arrow.style.rotate=Math.atan2((point.y-before.y)*surface.offsetHeight,(point.x-before.x)*surface.offsetWidth)+'rad';
    place(ghost, anchor.x + finish.x - anchor.width / 2, anchor.y + finish.y - anchor.height / 2);
    ghost.style.width = anchor.width * 100 + '%';
    ghost.style.height = anchor.height * 100 + '%';
    for (const { point, node } of handles) place(node, anchor.x + point.x, anchor.y + point.y);
    for (const { first, last, line } of tangents) {
      line.setAttribute('x1', String(anchor.x + first.x));
      line.setAttribute('y1', String(anchor.y + first.y));
      line.setAttribute('x2', String(anchor.x + last.x));
      line.setAttribute('y2', String(anchor.y + last.y));
    }
  }

  let previous = itemAt(itemAt(segments, 0).points, 0);
  let subpath = previous;
  for (const [segmentIndex, segment] of segments.entries()) {
    const points = segment.points;
    if (segment.command === 'C') {
      for (const [first, last] of [[previous, itemAt(points, 0)], [itemAt(points, 1), itemAt(points, 2)]] as const) {
        const line = document.createElementNS(svgNamespace, 'line');
        line.classList.add('office-slide-motion-tangent');
        tangents.push({ first, last, line });
        svg.prepend(line);
      }
    }
    if (segment.command === 'M') subpath = itemAt(points, 0);
    previous = itemAt(points, points.length - 1) ?? subpath;
    for (const [index, point] of points.entries()) {
      const type = segmentIndex === 0 && segment === end ? 'closed' : segmentIndex === 0 ? 'start'
        : segment.command === 'C' && index < 2 ? 'control'
          : segment === end ? 'end' : 'vertex';
      const key = segmentIndex + ':' + index;
      const label = officeLabel(app, captions[type]) + (type === 'vertex' || type === 'control' ? ' ' + (handles.length + 1) : '');
      const handle = button(label, event => event.stopPropagation(), undefined, 'office-slide-motion-handle');
      handle.replaceChildren();
      handle.dataset.slideMotionHandle = type;
      handle.dataset.slideMotionPoint = key;
      handle.title = label;
      handles.push({ point, node: handle });
      overlay.append(handle);

      handle.addEventListener('pointerdown', start => {
        if (start.button !== 0) return;
        start.preventDefault();
        start.stopPropagation();
        handle.focus({ preventScroll: true });
        const rect = surface.getBoundingClientRect();
        if (!rect.width || !rect.height) return;
        const previous = { ...point };
        const value = (event: PointerEvent) => ({
          x: coordinate(previous.x + (event.clientX - start.clientX) / rect.width),
          y: coordinate(previous.y + (event.clientY - start.clientY) / rect.height),
        });
        let moved = false;
        trackPointer(start, signal, (event, preview) => {
          if (!moved && Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) < 3) return;
          // Focusing the handle can reattach the overlay. Capture only once
          // the first real movement has established a drag.
          if (!moved && start.isTrusted) handle.setPointerCapture(start.pointerId);
          moved = true;
          preview(() => {
            Object.assign(point, value(event));
            paint();
            readout.show(point.x + ' · ' + point.y, event);
          });
        }, event => {
          readout.remove();
          if (handle.hasPointerCapture(start.pointerId)) handle.releasePointerCapture(start.pointerId);
          Object.assign(point, previous);
          // A fast release can be delivered before a coalesced pointermove.
          if (event && (moved || Math.hypot(event.clientX - start.clientX, event.clientY - start.clientY) >= 3)) {
            const next = value(event);
            if (next.x !== point.x || next.y !== point.y) {
              Object.assign(point, next);
              const path = encode();
              Object.assign(point, previous);
              commit(path, key);
            }
          }
          if (overlay.isConnected) paint();
        });
      }, { signal });
      handle.addEventListener('keydown', event => {
        const arrows: Record<string, readonly [number, number]> = {
          ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0],
        };
        const direction = arrows[event.key];
        if (!direction) return;
        event.preventDefault();
        event.stopPropagation();
        const step = event.shiftKey ? .01 : .001;
        const previous = { ...point };
        point.x = coordinate(point.x + direction[0] * step);
        point.y = coordinate(point.y + direction[1] * step);
        const path = encode();
        Object.assign(point, previous);
        commit(path, key);
      }, { signal });
    }
  }
  surface.append(overlay);
  const resize = new ResizeObserver(paint);
  resize.observe(surface);
  resize.observe(target);
  signal.addEventListener('abort', () => { resize.disconnect(); overlay.remove() }, { once: true });
  paint();
  return overlay;
}

export type MotionDrawing='line'|'curve'|'polygon'|'freehand'|'outline';

function smoothThrough(points:Point[]):Segment[] {
  return points.map((end,index)=>{
    if(!index)return {command:'M',points:[end]};
    const start=itemAt(points, index-1);
    const previous=points[index-2]??start;
    const next=points[index+1]??end;
    return {command:'C',points:[
      {x:coordinate(start.x+(end.x-previous.x)/6),y:coordinate(start.y+(end.y-previous.y)/6)},
      {x:coordinate(end.x-(next.x-start.x)/6),y:coordinate(end.y-(next.y-start.y)/6)},end,
    ]};
  });
}

// Trace only geometry from the chosen drawing. Markers, text and its frame
// are independent DOM nodes and must not be included in the motion.
function motionOutline(surface:HTMLElement,target:HTMLElement) {
  const path=target.querySelector<SVGPathElement>(':scope > svg.office-slide-geometry path');
  const tx=path?.getScreenCTM();
  if(!path||!tx||path.getTotalLength()<=0)return;
  const box=surface.getBoundingClientRect();
  const length=path.getTotalLength();
  const start=path.getPointAtLength(0).matrixTransform(tx);
  const points=Array.from({length:65},(_,i)=>{
    const p=path.getPointAtLength(length*i/64).matrixTransform(tx);
    return {x:coordinate((p.x-start.x)/box.width),y:coordinate((p.y-start.y)/box.height)};
  });
  const closed=!itemAt(points, 64).x&&!itemAt(points, 64).y;
  if(closed)points.pop();
  const parts:Segment[]=points.map((point,index)=>({command:index?'L':'M',points:[point]}));
  if(closed)parts.push({command:'Z',points:[]});
  return serialize(parts)+' E';
}

export function drawSlideMotion(app:Workbench,surface:HTMLElement,target:HTMLElement,type:MotionDrawing,
  parent:AbortSignal,commit:(path:string)=>void) {
  if(type==='outline') {
    const path=motionOutline(surface,target);
    if(!path)throw new Error(officeLabel(app,['请先选择有轮廓的自选图形','Select a shape with an outline']));
    commit(path);
    return;
  }
  const events=new AbortController();
  const signal=AbortSignal.any([events.signal,parent]);
  if(signal.aborted)return;
  const cover=element('div','office-slide-motion-path office-motion-draft');
  cover.tabIndex=0;
  const help=officeLabel(app,type==='freehand'||type==='line'
    ?['拖动绘制，Esc 取消','Drag to draw. Esc cancels.']
    :['单击添加节点，双击或回车完成，Esc 取消','Click to add points. Double-click or Enter finishes. Esc cancels.']);
  cover.setAttribute('aria-label',help);
  const svg=document.createElementNS(svgNamespace,'svg');
  svg.setAttribute('viewBox','0 0 1 1');
  svg.setAttribute('preserveAspectRatio','none');
  const trace=document.createElementNS(svgNamespace,'path');
  trace.classList.add('office-slide-motion-trace');
  svg.append(trace);
  cover.append(svg,element('span','office-motion-hint',help));
  surface.append(cover);
  cover.focus({preventScroll:true});
  const points:Point[]=[];
  let pointer:number|undefined;
  const drag=type==='freehand'||type==='line';
  const position=(event:PointerEvent)=>{
    const frame=surface.getBoundingClientRect();
    const shape=target.getBoundingClientRect();
    return {x:coordinate((event.clientX-shape.x-shape.width/2)/frame.width),
      y:coordinate((event.clientY-shape.y-shape.height/2)/frame.height)};
  };
  const distance=(a:Point,b:Point)=>{
    const frame=surface.getBoundingClientRect();
    return Math.hypot((a.x-b.x)*frame.width,(a.y-b.y)*frame.height);
  };
  const segments=(list:Point[]):Segment[]=>type==='curve'?smoothThrough(list)
    :list.map((point,index)=>({command:index?'L':'M',points:[point]}));
  const redraw=(preview?:Point)=>{
    const frame=surface.getBoundingClientRect();
    const box=target.getBoundingClientRect();
    trace.setAttribute('transform','translate('+((box.x+box.width/2-frame.x)/frame.width)+' '+((box.y+box.height/2-frame.y)/frame.height)+')');
    trace.setAttribute('d',serialize(segments(preview?[...points,preview]:points)));
  };
  const stop=()=>events.abort();
  const finish=()=>{
    const closed=type==='polygon'&&points.length>3&&distance(itemAt(points, 0),itemAt(points, points.length - 1))<8;
    if(closed)points.pop();
    const path=segments(points);
    if(closed)path.push({command:'Z',points:[]});
    stop();
    if(points.length>1)commit(serialize(path)+' E');
  };
  signal.addEventListener('abort',()=>cover.remove(),{once:true});
  cover.addEventListener('pointerdown',event=>{
    event.preventDefault();
    event.stopPropagation();
    if(pointer!==undefined||event.button!==0)return;
    const p=position(event);
    if(!points.length||distance(itemAt(points, points.length - 1),p)>1)points.push(p);
    if(drag) {
      pointer=event.pointerId;
      cover.setPointerCapture(pointer);
    }
    redraw();
  },{signal});
  cover.addEventListener('pointermove',event=>{
    if(!points.length||drag && event.pointerId!==pointer)return;
    const p=position(event);
    if(type==='freehand') {
      const samples=event.getCoalescedEvents?.()??[];
      for(const sample of samples.length?samples:[event]){
        const next=position(sample);
        if(points.length<790&&distance(itemAt(points, points.length - 1),next)>=3)points.push(next);
      }
    }
    redraw(p);
  },{signal});
  cover.addEventListener('pointerup',event=>{
    if(!drag||event.pointerId!==pointer)return;
    const p=position(event);
    if(distance(itemAt(points, points.length - 1),p)>1)points.push(p);
    if(points.length<2&&type==='line'){pointer=undefined;return}
    finish();
  },{signal});
  cover.addEventListener('pointercancel',stop,{signal});
  cover.addEventListener('click',event=>event.stopPropagation(),{signal});
  cover.addEventListener('dblclick',event=>{event.stopPropagation();if(!drag)finish()},{signal});
  window.addEventListener('keydown',event=>{
    if(!['Escape','Enter','Backspace'].includes(event.key))return;
    event.preventDefault();
    event.stopImmediatePropagation();
    if(event.key==='Escape')stop();
    else if(event.key==='Enter')finish();
    else {points.pop();redraw()}
  },{signal,capture:true});
  window.addEventListener('pointerdown',event=>{if(!(event.target instanceof Node) || !cover.contains(event.target))stop()},{signal,capture:true});
  return stop;
}
