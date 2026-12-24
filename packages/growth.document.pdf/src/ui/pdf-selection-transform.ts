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
import { isBox } from '@mokrew/contracts/pdf-values';
import { button, element } from '@mokrew/workbench/ui/elements';
import { numbers, itemAt, numeric, object } from '@mokrew/contracts/field-values';
import type { Fields } from '@mokrew/contracts/field-values';
import { menuRect } from '@mokrew/workbench/workbench';

type Point = { x:number; y:number };
type Anchor = 0 | .5 | 1;
type Grip = readonly [Anchor, Anchor];
type Placement = { x:number; y:number; width:number; height:number; rotation:number; flipX:boolean; skewX?:number };
type DragPoint = Pick<PointerEvent,'clientX'|'clientY'|'shiftKey'|'altKey'|'ctrlKey'|'metaKey'>;
type Labels = { grip: (grip: Grip) => string; shortcut: string; rotate?: string; rotateHint?:string };
type ApplyPlacement = (position:Placement)=>Promise<void>;
type Band = {
  onPaper: (point:Point) => Point;
  fromScreen: (x:number,y:number) => Point;
  viewport: HTMLElement;
  page: HTMLElement;
  pageWidth?: number;
  unit: number;
  signal: AbortSignal;
  preview?: string;
  persistentPreview?:boolean;
  viewRotation: () => number;
  snap?: (points:Point[])=>Point;
  clearGuides?: ()=>void;
  report: (error:unknown)=>void;
};
const corners: readonly Grip[] = [[0,0],[1,0],[1,1],[0,1]];
const grips: readonly Grip[] = [...corners, [.5,0], [1,.5], [.5,1], [0,.5]];
const svgNamespace = 'http://www.w3.org/2000/svg';

function containsPoint(bounds:DOMRect, {clientX:x,clientY:y}:DragPoint): boolean {
  return x>=bounds.left && x<bounds.right && y>=bounds.top && y<bounds.bottom;
}

function scrollVelocity(point:number, first:number, last:number): number {
  const edge=24;
  const towardStart=Math.min(0,(point-first-edge)/edge);
  const towardEnd=Math.max(0,(point-last+edge)/edge);
  return Math.max(-1,Math.min(1,towardStart+towardEnd));
}

export function pdfWidgetBox(widget: Fields): [number,number,number,number] | undefined {
  const box=widget.rect;
  return isBox(box) && box[2]>box[0] && box[3]>box[1]
    ? box : undefined;
}

function imageMatrix(value: unknown) {
  if (!numbers(value) || value.length !== 6) return;
  return new DOMMatrix(value);
}

function imageCrop(image: Fields) {
  const crop = object(image.editableCrop);
  return { left:numeric(crop.left), top:numeric(crop.top), right:numeric(crop.right), bottom:numeric(crop.bottom) };
}

export function pdfImageContains(image: Fields, point: Point): boolean {
  const matrix = imageMatrix(image.transform);
  if (!matrix) {
    const box = object(image.editablePlacement ?? image.bounds ?? image);
    const x=numeric(box.x), y=numeric(box.y);
    return point.x >= x && point.x <= x+numeric(box.width) && point.y >= y && point.y <= y+numeric(box.height);
  }
  const uv = matrix.inverse().transformPoint(point);
  const crop = imageCrop(image);
  return uv.x >= crop.left && uv.x <= 1-crop.right && uv.y >= crop.bottom && uv.y <= 1-crop.top;
}

function transformVector(matrix: DOMMatrix, {x,y}: Point): Point {
  return { x:matrix.a*x + matrix.c*y, y:matrix.b*x + matrix.d*y };
}

export function pdfImagePlacementMatrix(position: Placement) {
  const skew=(position.skewX??0)*Math.PI/180;
  return new DOMMatrix().translate(position.x + position.width/2, position.y + position.height/2)
    .rotate(position.rotation).multiply(new DOMMatrix([position.width*(position.flipX?-1:1),0,
      position.height*Math.sin(skew),position.height*Math.cos(skew),0,0])).translate(-.5,-.5);
}

export function pdfImageTransformHandle(image: Fields, band: Band, labels: Labels,
  apply: ApplyPlacement) {
  const properties = object(image.editablePlacement);
  const position: Placement = {
    x:numeric(properties.x), y:numeric(properties.y), width:numeric(properties.width), height:numeric(properties.height),
    rotation:numeric(properties.rotation), flipX:properties.flipX === true,
    ...(typeof properties.skewX==='number'?{skewX:properties.skewX}:{}),
  };
  const matrix = imageMatrix(image.transform);
  if (!Object.keys(object(image.editTarget)).length || !matrix || position.width <= 0 || position.height <= 0) return;
  return placementTransform(position, matrix, imageCrop(image), band, labels, 'pdf-image-transform', apply, image.opacity);
}

export function pdfAnnotationTransformHandle(bounds: [number,number,number,number], band: Band, labels: Labels,
  apply: ApplyPlacement, kind:'widget'|'link'|'box'|'comment') {
  const [x, y, right, top] = bounds;
  const position = { x, y, width:right-x, height:top-y, rotation:0, flipX:false };
  if (position.width <= 0 || position.height <= 0) return;
  return placementTransform(position, pdfImagePlacementMatrix(position), { left:0,right:0,top:0,bottom:0 },
    band, labels, kind==='widget'?'pdf-widget-transform':'pdf-annotation-transform', apply, undefined, kind!=='comment');
}

function placementTransform(position: Placement, painted: DOMMatrix, crop: ReturnType<typeof imageCrop>,
  band: Band, labels: Labels, className: string, apply: ApplyPlacement, opacity?: unknown, resizable=true) {
  const pageToImage = painted.inverse();
  if (!Number.isFinite(pageToImage.a)) return;

  // The writable matrix can sit inside an earlier page transform.
  const original = pdfImagePlacementMatrix(position);
  const parent = painted.multiply(original.inverse());
  const pageToParent = parent.inverse();
  const visibleWidth = 1-crop.left-crop.right, visibleHeight = 1-crop.top-crop.bottom;
  const localGrip = ([u,v]: readonly [number,number]) => ({ x:crop.left + u * visibleWidth, y:crop.bottom + v * visibleHeight });
  const root = element('div',className);
  root.toggleAttribute('data-pdf-placement-preview',Boolean(band.persistentPreview));
  const svg = document.createElementNS(svgNamespace,'svg');
  svg.setAttribute('viewBox','0 0 1000 1000');
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('aria-hidden','true');
  const ghost = document.createElementNS(svgNamespace,'g');
  ghost.setAttribute('class','pdf-image-transform-preview');
  if (typeof opacity === 'number' && Number.isFinite(opacity)) {
    ghost.style.opacity = String(.82*Math.max(0,Math.min(1,opacity)));
  }
  if (band.preview) {
    const cropped = document.createElementNS(svgNamespace,'svg');
    cropped.setAttribute('viewBox',[crop.left,crop.top,visibleWidth,visibleHeight].join(' '));
    Object.entries({ x:crop.left, y:crop.top, width:visibleWidth, height:visibleHeight })
      .forEach(([key,value])=>cropped.setAttribute(key,String(value)));
    const bitmap = document.createElementNS(svgNamespace,'image');
    bitmap.setAttribute('width','1');
    bitmap.setAttribute('height','1');
    bitmap.setAttribute('preserveAspectRatio','none');
    bitmap.setAttribute('href',band.preview);
    cropped.append(bitmap);
    ghost.append(cropped);
  }
  const boundary = document.createElementNS(svgNamespace,'polygon');
  svg.append(ghost,boundary);
  root.append(svg);
  const handles = (resizable ? grips : []).map(grip=>{
    const label = labels.grip(grip);
    const handle = button(label,()=>{},undefined,'pdf-image-transform-handle');
    handle.textContent = '';
    handle.dataset.pdfImageCorner = grip.join(',');
    handle.title = label + ' · ' + labels.shortcut;
    handle.dataset.hint = handle.title;
    handle.addEventListener('pointerdown',event=>begin(event,grip),{signal:band.signal});
    handle.addEventListener('pointerenter', () => cursor(handle, grip, painted), { signal: band.signal });
    root.append(handle);
    return handle;
  });
  const rotation=labels.rotate ? button(labels.rotate,()=>{},'rotate-cw','pdf-image-rotate-handle') : undefined;
  const connector=rotation && document.createElementNS(svgNamespace,'line');
  if (rotation && connector) {
    rotation.title=[labels.rotate,labels.rotateHint].filter(Boolean).join(' · ');
    rotation.dataset.hint=rotation.title;
    connector.classList.add('pdf-rotation-connector');
    svg.append(connector);
    root.append(rotation);
    rotation.addEventListener('pointerdown',event=>begin(event,'rotate'),{signal:band.signal});
  }

  function cursor(handle: HTMLElement, grip: Grip, matrix: DOMMatrix): void {
    const [u,v]=grip;
    const horizontal=(u-.5)/Math.hypot(matrix.a,matrix.b);
    const vertical=(v-.5)/Math.hypot(matrix.c,matrix.d);
    const x=matrix.a*horizontal + matrix.c*vertical;
    const y=matrix.b*horizontal + matrix.d*vertical;
    const angle = Math.atan2(-y,x) * 180 / Math.PI + band.viewRotation();
    const direction = ((Math.round(angle / 45) % 4) + 4) % 4;
    handle.style.cursor = itemAt(['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'], direction);
  }
  if (className==='pdf-image-transform' && band.pageWidth && handles.length) {
    // A fitted spread can make eight fixed-size hit areas cover a whole
    // image. Limit them by the distance between projected grips and the
    // center. Page-relative CSS units follow scale changes before first paint.
    const points=grips.map(grip=>painted.transformPoint(localGrip(grip)));
    points.push(painted.transformPoint(localGrip([.5,.5])));
    let gap=Infinity;
    for (const [index,point] of points.entries()) for (let i=0;i<index;i++) {
      const other=itemAt(points, i);
      gap=Math.min(gap,Math.max(Math.abs(point.x-other.x),Math.abs(point.y-other.y)));
    }
    root.style.setProperty('--pdf-image-grip-gap',gap*100/band.pageWidth+'cqw');
  }
  function paint(matrix: DOMMatrix, dragging = false) {
    root.toggleAttribute('data-pdf-image-dragging',dragging);
    const paper = (x:number,y:number) => band.onPaper(matrix.transformPoint({x,y}));
    const coordinates = corners.map(corner=>band.onPaper(matrix.transformPoint(localGrip(corner))));
    boundary.setAttribute('points',coordinates.map(point=>`${point.x*1000},${point.y*1000}`).join(' '));
    for (const [index,handle] of handles.entries()) {
      const grip=itemAt(grips, index);
      const point = band.onPaper(matrix.transformPoint(localGrip(grip)));
      handle.style.left = point.x*100+'%';
      handle.style.top = point.y*100+'%';
      cursor(handle, grip, matrix);
    }
    if (rotation && connector) {
      const width=Math.max(1,root.clientWidth),height=Math.max(1,root.clientHeight);
      const center=band.onPaper(matrix.transformPoint(localGrip([.5,.5])));
      const getPosition=(edge:Grip)=>{
        const a=band.onPaper(matrix.transformPoint(localGrip(edge)));
        const dx=(a.x-center.x)*width,dy=(a.y-center.y)*height;
        const length=Math.hypot(dx,dy)||1;
        return { a, b:{x:a.x+dx/length*25/width,y:a.y+dy/length*25/height} };
      };
      const top=getPosition([.5,1]);
      const {a,b}=root.clientWidth && (top.b.x<.02||top.b.x>.98||top.b.y<.02||top.b.y>.98) ? getPosition([.5,0]) : top;
      for (const [key,value] of Object.entries({x1:a.x,y1:a.y,x2:b.x,y2:b.y})) connector.setAttribute(key,String(value*1000));
      rotation.style.left=b.x*100+'%';
      rotation.style.top=b.y*100+'%';
    }
    if ((dragging || band.persistentPreview) && band.preview) {
      const topLeft=paper(0,1), topRight=paper(1,1), bottomLeft=paper(0,0);
      const values = [topRight.x-topLeft.x,topRight.y-topLeft.y,bottomLeft.x-topLeft.x,
        bottomLeft.y-topLeft.y,topLeft.x,topLeft.y].map(value=>value*1000);
      ghost.setAttribute('transform',`matrix(${values.join(' ')})`);
    }
  }
  paint(painted);
  if (rotation) {
    const initialSize=new ResizeObserver(()=>{ if (!gesture && !settling) paint(painted) });
    initialSize.observe(root);
    band.signal.addEventListener('abort',()=>initialSize.disconnect(),{once:true});
  }
  let gesture: AbortController | undefined;
  let settling=false;

  function begin(event: PointerEvent, corner?: Grip|'rotate') {
    if (event.button !== 0 || gesture || settling || band.signal.aborted || !root.isConnected) return;
    if (corner) {
      event.preventDefault();
      event.stopPropagation();
    }
    const owner = new AbortController();
    gesture = owner;
    const signal = AbortSignal.any([owner.signal,band.signal]);
    const start = band.fromScreen(event.clientX,event.clientY);
    const grip = corner && corner!=='rotate' ? localGrip(corner) : {x:0,y:0};
    const gripOnPage = painted.transformPoint(grip);
    const capture = event.currentTarget instanceof Element ? event.currentTarget : undefined;
    const {viewport,page}=band;
    let dragging = false;
    let cancelled = false;
    let frame: number | undefined;
    let latest: DragPoint=event;
    let updatedAt: number | undefined;
    const readout=element('div','pdf-transform-value'+(corner==='rotate'?' pdf-image-angle':''));
    readout.setAttribute('aria-hidden','true');
    const physical=(value:number)=>Number((value*band.unit).toFixed(1));
    function showReadout(value:Placement,bounds:DOMRect):void {
      readout.textContent=corner==='rotate' ? Number(value.rotation.toFixed(1))+'°' : corner ?
        `${physical(value.width)} × ${physical(value.height)} pt` : `X ${physical(value.x)} · Y ${physical(value.y)} pt`;
      if (!readout.isConnected) viewport.append(readout);
      const measured=readout.getBoundingClientRect();
      const {x,y}=menuRect({x:latest.clientX,y:latest.clientY,width:0,height:0},measured,bounds,
        {point:true,gap:16,padding:6});
      readout.style.left=x+'px';
      readout.style.top=y+'px';
    }

    function placement(next: DragPoint): Placement {
      const point = band.fromScreen(next.clientX,next.clientY);
      if (corner==='rotate') {
        const center=original.transformPoint({x:.5,y:.5});
        const angle=(point:Point)=>{
          const p=pageToParent.transformPoint(point);
          return Math.atan2(p.y-center.y,p.x-center.x)*180/Math.PI;
        };
        const delta=angle(point)-angle(start);
        let rotation=position.rotation+delta;
        if (next.shiftKey) rotation=Math.round(rotation/15)*15;
        return {...position,rotation:(rotation%360+360)%360};
      }
      const dx = point.x-start.x, dy = point.y-start.y;
      const delta = { x:next.shiftKey ? Math.round((gripOnPage.x+dx)/8)*8-gripOnPage.x : dx,
        y:next.shiftKey ? Math.round((gripOnPage.y+dy)/8)*8-gripOnPage.y : dy };
      if (!corner) {
        let snapped=delta;
        if (!next.shiftKey && !next.altKey && band.snap) {
          const moved=corners.map(grip=>{
            const point=painted.transformPoint(localGrip(grip));
            return {x:point.x+delta.x,y:point.y+delta.y};
          });
          const offset=band.snap(moved);
          snapped={x:delta.x+offset.x,y:delta.y+offset.y};
        } else band.clearGuides?.();
        const translated = transformVector(pageToParent,snapped);
        return { ...position, x:position.x+translated.x, y:position.y+translated.y };
      }
      const [u,v] = corner;
      const resized = transformVector(pageToImage,delta);
      const factor = next.altKey ? 2 : 1;
      let width = Math.max(1,position.width*(1+(2*u-1)*resized.x/visibleWidth*factor));
      let height = Math.max(1,position.height*(1+(2*v-1)*resized.y/visibleHeight*factor));
      if (next.ctrlKey || next.metaKey) {
        const x = width / position.width, y = height / position.height;
        const scale = Math.max(1 / position.width, 1 / position.height, Math.abs(x - 1) >= Math.abs(y - 1) ? x : y);
        width = position.width * scale;
        height = position.height * scale;
      }
      const opposite = localGrip(next.altKey ? [.5,.5] : [(1-u), (1-v)]);
      const anchor = original.transformPoint(opposite);
      const offset = pdfImagePlacementMatrix({ ...position,x:0,y:0,width,height }).transformPoint(opposite);
      return { ...position, x:anchor.x-offset.x, y:anchor.y-offset.y, width, height };
    }
    const changed = (next: PointerEvent) => Math.hypot(next.clientX-event.clientX,next.clientY-event.clientY)>=4;
    const canDrop = (point:DragPoint,bounds = viewport.getBoundingClientRect()) =>
      Boolean(corner) || page.isConnected && containsPoint(bounds,point) && containsPoint(page.getBoundingClientRect(),point);
    function reset() {
      if (frame !== undefined) cancelAnimationFrame(frame);
      frame = undefined;
      viewport.removeAttribute('data-pdf-object-drag');
      band.clearGuides?.();
      readout.remove();
      if (!settling) paint(painted);
    }
    function update(now:number) {
      frame = undefined;
      const bounds = viewport.getBoundingClientRect();
      if (!corner && containsPoint(bounds,latest)) {
        const x = scrollVelocity(latest.clientX,bounds.left,bounds.left+viewport.clientWidth);
        const y = scrollVelocity(latest.clientY,bounds.top,bounds.top+viewport.clientHeight);
        const elapsed = Math.min(32,now-(updatedAt??now));
        const left = viewport.scrollLeft, top = viewport.scrollTop;
        if (x || y) {
          viewport.scrollBy({left:x*elapsed*.8,top:y*elapsed*.8,behavior:'instant'});
          if (!elapsed || Math.abs(left-viewport.scrollLeft)+Math.abs(top-viewport.scrollTop)>.01) {
            frame = requestAnimationFrame(update);
          }
        }
      }
      updatedAt=now;
      if (!canDrop(latest,bounds)) {
        viewport.dataset.pdfObjectDrag='no-drop';
        band.clearGuides?.();
        readout.remove();
        paint(painted);
        return;
      }
      if (!corner) viewport.dataset.pdfObjectDrag='move';
      const result=placement(latest);
      const matrix=parent.multiply(pdfImagePlacementMatrix(result));
      paint(matrix,true);
      showReadout(result,bounds);
    }
    signal.addEventListener('abort',()=>{
      gesture = undefined;
      if (capture?.hasPointerCapture(event.pointerId)) capture.releasePointerCapture(event.pointerId);
      reset();
    },{once:true});
    document.addEventListener('pointermove',next=>{
      if (next.pointerId !== event.pointerId || cancelled || !dragging && !changed(next)) return;
      if (!dragging) {
        window.getSelection()?.removeAllRanges();
        try { capture?.setPointerCapture(event.pointerId) } catch { /* Synthetic events have no active pointer. */ }
      }
      dragging = true;
      next.preventDefault();
      next.stopPropagation();
      latest = next;
      frame ??= requestAnimationFrame(update);
    },{signal,capture:true});
    document.addEventListener('pointerup',next=>{
      if (next.pointerId !== event.pointerId) return;
      const commit = !cancelled && (dragging || changed(next));
      if (corner || commit || cancelled) {
        next.preventDefault();
        next.stopPropagation();
      }
      const result = commit && canDrop(next) ? placement(next) : undefined;
      if (result && (['x','y','width','height','rotation','flipX','skewX'] as const).some(key=>position[key] !== result?.[key])) {
        settling=true;
        root.dataset.pdfTransformPending='';
        paint(parent.multiply(pdfImagePlacementMatrix(result)),true);
        void Promise.resolve().then(()=>apply(result)).catch(band.report).finally(()=>{
          settling=false;
          delete root.dataset.pdfTransformPending;
          if (root.isConnected && !band.signal.aborted) paint(painted);
        });
      }
      owner.abort();
    },{signal,capture:true});
    document.addEventListener('pointercancel',next=>{
      if (next.pointerId === event.pointerId) owner.abort();
    },{signal,capture:true});
    capture?.addEventListener('lostpointercapture',next=>{
      if (next instanceof PointerEvent && next.pointerId === event.pointerId) owner.abort();
    },{signal});
    function key(next:KeyboardEvent) {
      if (!dragging || cancelled || next.isComposing) return;
      if (next.type==='keydown' && next.key==='Escape') {
        next.preventDefault();
        next.stopImmediatePropagation();
        cancelled = true;
        reset();
      } else if (['Alt','Control','Meta','Shift'].includes(next.key)) {
        latest = {clientX:latest.clientX,clientY:latest.clientY,altKey:next.altKey,ctrlKey:next.ctrlKey,
          metaKey:next.metaKey,shiftKey:next.shiftKey};
        frame ??= requestAnimationFrame(update);
      }
    }
    window.addEventListener('keydown',key,{signal,capture:true});
    window.addEventListener('keyup',key,{signal,capture:true});
    window.addEventListener('blur',()=>owner.abort(),{signal});
  }

  return { element:root, move:begin };
}
