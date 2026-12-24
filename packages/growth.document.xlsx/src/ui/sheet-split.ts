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
import type { SheetAxis } from './sheet-dimensions.js';

type Geometry = { editable: boolean; width: number; height: number; headingWidth: number; headingHeight: number; rtl: boolean; horizontal: boolean; vertical: boolean };
type Drag = { axis: SheetAxis; pointer: number; start: number; boundary: number; current: number; scale: number; moved: boolean };

export function mountSheetSplitters(grid: HTMLElement, signal: AbortSignal, label: (zh: string,en: string)=>string,
  ready: () => boolean, apply: (axis: SheetAxis, size: number) => void) {
  const layer = element('div','worksheet-splitters');
  const guide = element('div','worksheet-split-guide');
  guide.hidden = true;
  layer.append(guide);
  grid.append(layer);
  let geometry: Geometry | undefined;
  let drag: Drag | undefined;
  const handles = new Map<SheetAxis,HTMLElement>();
  function bounds(axis: SheetAxis): {boundary:number;heading:number;total:number} | undefined {
    if (!geometry) return;
    return axis==='column' ? {boundary:geometry.width,heading:geometry.headingWidth,total:grid.clientWidth}
      : {boundary:geometry.height,heading:geometry.headingHeight,total:grid.clientHeight};
  }
  function constrain(axis: SheetAxis, position: number): number {
    const extent = bounds(axis);
    return extent ? Math.max(extent.heading+1,Math.min(extent.total*.76,position)) : position;
  }
  function showAt(control: HTMLElement, axis: SheetAxis, position: number): void {
    control.style[axis==='column' ? 'insetInlineStart' : 'top'] = position+'px';
  }
  function cancel(): Drag | undefined {
    const previous = drag;
    drag = undefined;
    guide.hidden = true;
    if (previous && grid.hasPointerCapture(previous.pointer)) grid.releasePointerCapture(previous.pointer);
    return previous;
  }

  for (const axis of ['column','row'] as const) {
    const handle = element('div','worksheet-splitter');
    handle.hidden = true;
    handle.dataset.axis = axis;
    handle.tabIndex = 0;
    handle.setAttribute('role','separator');
    handle.setAttribute('aria-orientation',axis==='column' ? 'vertical' : 'horizontal');
    const caption = axis==='column' ? label('垂直分割条','Vertical pane divider') : label('水平分割条','Horizontal pane divider');
    handle.setAttribute('aria-label',caption);
    handle.title = caption;
    handle.addEventListener('pointerdown',event=>{
      const extent = bounds(axis);
      if (!extent || event.button!==0 || drag || !ready()) return;
      event.preventDefault();
      handle.focus({preventScroll:true});
      const horizontal = axis==='column';
      const box = grid.getBoundingClientRect();
      const scale = horizontal ? box.width/Math.max(1,grid.clientWidth) : box.height/Math.max(1,grid.clientHeight);
      if (!scale) return;
      drag = {axis,pointer:event.pointerId,start:horizontal?event.clientX:event.clientY,
        boundary:extent.boundary,current:extent.boundary,scale,moved:false};
    });
    handle.addEventListener('dblclick',event=>{
      if (!ready()) return;
      event.preventDefault();
      apply(axis,0);
    });
    handle.addEventListener('keydown',event=>{
      if (!ready()) return;
      const extent = bounds(axis);
      const direction = axis==='column' ? (geometry?.rtl ? 1 : -1) : -1;
      const change: Partial<Record<string, number>> = axis==='column' ? {ArrowLeft:direction,ArrowRight:-direction} : {ArrowUp:-1,ArrowDown:1};
      const step = change[event.key];
      if (!extent || step===undefined && event.key!=='Delete') return;
      event.preventDefault();
      event.stopPropagation();
      apply(axis,step===undefined ? 0 : constrain(axis,extent.boundary+step*16)-extent.heading);
    });
    layer.append(handle);
    handles.set(axis,handle);
  }
  function update(event: PointerEvent): void {
    if (!drag || event.pointerId!==drag.pointer) return;
    const horizontal = drag.axis==='column';
    const position = horizontal ? event.clientX : event.clientY;
    const delta = position-drag.start;
    if (!drag.moved) {
      if (event.type!=='pointermove' || Math.abs(delta)<4) return;
      drag.moved = true;
      grid.setPointerCapture(event.pointerId);
    }
    drag.current = constrain(drag.axis,drag.boundary+delta/drag.scale*(horizontal && geometry?.rtl ? -1 : 1));
    guide.hidden = false;
    guide.dataset.axis = drag.axis;
    showAt(guide,drag.axis,drag.current);
  }
  window.addEventListener('pointermove',update,{signal});
  window.addEventListener('pointerup',event=>{
    if (event.pointerId!==drag?.pointer) return;
    update(event);
    const finished = cancel();
    const extent = finished && bounds(finished.axis);
    if (finished?.moved && extent && Math.abs(finished.current-finished.boundary)>=1 && ready()) {
      apply(finished.axis,finished.current-extent.heading);
    }
  },{signal});
  const lost = (event: PointerEvent)=>{ if (event.pointerId===drag?.pointer) cancel() };
  window.addEventListener('pointercancel',lost,{signal});
  grid.addEventListener('lostpointercapture',lost,{signal});
  window.addEventListener('keydown',event=>{
    if (event.key!=='Escape' || !drag) return;
    event.preventDefault();
    event.stopPropagation();
    // The editor keeps the preview under the held mouse after Escape. Only a
    // pointer release commits. Pointer cancellation or loss still aborts.
    if (!drag.moved) cancel();
  },{capture:true,signal});
  window.addEventListener('blur',cancel,{signal});
  signal.addEventListener('abort',cancel,{once:true});
  return {
    cancel,
    paint(next?: Geometry) {
      geometry = next;
      for (const [axis,handle] of handles) {
        const visible = axis==='column' ? next?.vertical : next?.horizontal;
        const extent = bounds(axis);
        handle.hidden = !visible;
        handle.tabIndex=next?.editable?0:-1;
        handle.setAttribute('aria-disabled',String(!next?.editable));
        if (!visible || !extent) continue;
        showAt(handle,axis,extent.boundary);
        handle.setAttribute('aria-valuenow',String(Math.round((extent.boundary-extent.heading)/extent.total*100)));
      }
    },
  };
}

export type SplitEdge = { direction:number; start:number; origin:number; applied:number };
export const splitEdge = (): SplitEdge => ({direction:0,start:0,origin:0,applied:0});

// Input events and frames use the same time origin. A queued release can
// predate the most recent paint. In that case replay just this edge from
// its entry position, so a busy renderer cannot add phantom steps.
export function stepSplitEdge(edge:SplitEdge, direction:number, time:number, column:boolean, offset:number) {
  if (direction !== edge.direction) {
    edge.direction = direction;
    edge.start = time;
    edge.origin = offset;
    edge.applied = 0;
  }
  if (!direction || time < edge.start) return;
  const expected = Math.floor((time-edge.start)/(column ? 440 : 190)) + (column && direction>0 ? 0 : 1);
  if (expected === edge.applied) return;
  if (expected < edge.applied) {
    edge.applied = expected;
    return {offset:edge.origin,count:expected};
  }
  const count = Math.min(16,expected-edge.applied);
  edge.applied += count;
  return {offset,count};
}
