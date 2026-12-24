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
type Point = { x:number; y:number };
type TouchActions = {
  pan(delta:Point):void;
  zoom(factor:number):void;
  tap():void;
  hold():void;
};
type Session = {
  first:Point; points:Map<number,Point>; actions:TouchActions;
  distance?:number; moved:boolean; held:boolean;
};

export function mountSheetTouch(grid:HTMLElement,start:(event:PointerEvent)=>TouchActions|undefined,
  mode:(touch:boolean)=>void,signal:AbortSignal): void {
  let current:Session|undefined;
  let timer:number|undefined;
  let frame=0;
  const coordinates=(event:PointerEvent)=>({x:event.clientX,y:event.clientY});
  const distance=(points:Iterable<Point, void, void>)=>{
    const [a,b]=points;
    return a&&b ? Math.hypot(b.x-a.x,b.y-a.y) : 0;
  };
  function stopHold(): void { window.clearTimeout(timer); timer=undefined }
  function paint(): void {
    frame=0;
    const gesture=current;
    if (!gesture || gesture.held) return;
    const latest=gesture.points.values().next().value;
    if (!latest) return;
    if (gesture.distance) {
      const span=distance(gesture.points.values());
      if (span) gesture.actions.zoom(span/gesture.distance);
      return;
    }
    const delta={x:latest.x-gesture.first.x,y:latest.y-gesture.first.y};
    if (!gesture.moved && Math.hypot(delta.x,delta.y)<7) return;
    gesture.moved=true;
    stopHold();
    gesture.actions.pan(delta);
  }
  function clear(): void {
    const gesture=current;
    current=undefined;
    stopHold();
    cancelAnimationFrame(frame);
    frame=0;
    for (const pointer of gesture?.points.keys() ?? []) {
      if (grid.hasPointerCapture(pointer)) grid.releasePointerCapture(pointer);
    }
  }
  const registered={signal,capture:true};
  grid.addEventListener('pointerdown',event=>{
    if (event.pointerType!=='touch') { mode(false); return }
    if (!current) {
      const actions=start(event);
      if (!actions) return;
      const gesture={first:coordinates(event),points:new Map<number,Point>(),actions,moved:false,held:false};
      current=gesture;
      mode(true);
      timer=window.setTimeout(()=>{
        if (current!==gesture || gesture.moved || gesture.points.size!==1) return;
        gesture.held=true;
        gesture.actions.hold();
      },520);
    }
    event.preventDefault();
    event.stopImmediatePropagation();
    current.points.set(event.pointerId,coordinates(event));
    grid.setPointerCapture(event.pointerId);
    if (current.points.size>1) {
      stopHold();
      current.moved=true;
      current.distance??=Math.max(1,distance(current.points.values()));
    }
  },registered);
  grid.addEventListener('pointermove',event=>{
    if (!current?.points.has(event.pointerId)) return;
    event.stopImmediatePropagation();
    current.points.set(event.pointerId,coordinates(event));
    if (!frame) frame=requestAnimationFrame(paint);
  },registered);
  grid.addEventListener('pointerup',event=>{
    const gesture=current;
    if (!gesture?.points.has(event.pointerId)) return;
    event.preventDefault();
    event.stopImmediatePropagation();
    if (frame) {
      cancelAnimationFrame(frame);
      paint();
    }
    gesture.points.delete(event.pointerId);
    if (gesture.points.size) return;
    clear();
    if (!gesture.moved && !gesture.held) gesture.actions.tap();
  },registered);
  for (const event of ['pointercancel','lostpointercapture'] as const) grid.addEventListener(event,entry=>{
    if (current?.points.has(entry.pointerId)) clear();
  },registered);
  signal.addEventListener('abort',clear,{once:true});
}
