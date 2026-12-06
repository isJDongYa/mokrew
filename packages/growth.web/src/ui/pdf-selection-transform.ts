import { button, element } from './dom.js';
import { numeric, object } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';

type Point = { x:number; y:number };
type Corner = readonly [0|1,0|1];
type Placement = { x:number; y:number; width:number; height:number; rotation:number; flipX:boolean };
type Band = {
  onPaper: (point:Point) => Point;
  fromScreen: (x:number,y:number) => Point;
  signal: AbortSignal;
  preview?: string;
};
const corners: readonly Corner[] = [[0,0],[1,0],[1,1],[0,1]];
const svgNamespace = 'http://www.w3.org/2000/svg';

function imageMatrix(value: unknown) {
  if (!Array.isArray(value) || value.length !== 6 || !value.every(Number.isFinite)) return;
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

function placementMatrix(position: Placement) {
  return new DOMMatrix().translate(position.x + position.width/2, position.y + position.height/2)
    .rotate(position.rotation).scale(position.width * (position.flipX ? -1 : 1), position.height).translate(-.5,-.5);
}

export function pdfImageTransformHandle(image: Fields, band: Band, label: (corner:Corner) => string,
  apply: (position:Fields) => void) {
  const properties = object(image.editablePlacement);
  const position: Placement = {
    x:numeric(properties.x), y:numeric(properties.y), width:numeric(properties.width), height:numeric(properties.height),
    rotation:numeric(properties.rotation), flipX:properties.flipX === true,
  };
  const matrix = imageMatrix(image.transform);
  if (!Object.keys(object(image.editTarget)).length || !matrix || position.width <= 0 || position.height <= 0) return;
  const painted: DOMMatrix = matrix;
  const pageToImage = painted.inverse();
  if (!Number.isFinite(pageToImage.a)) return;

  // The writable matrix can sit inside an earlier page transform.
  const original = placementMatrix(position);
  const parent = painted.multiply(original.inverse());
  const pageToParent = parent.inverse();
  const crop = imageCrop(image);
  const visibleWidth = 1-crop.left-crop.right, visibleHeight = 1-crop.top-crop.bottom;
  const localCorner = ([u,v]: Corner) => ({ x:u ? 1-crop.right : crop.left, y:v ? 1-crop.top : crop.bottom });
  const root = element('div','pdf-image-transform');
  const svg = document.createElementNS(svgNamespace,'svg');
  svg.setAttribute('viewBox','0 0 1000 1000');
  svg.setAttribute('preserveAspectRatio','none');
  svg.setAttribute('aria-hidden','true');
  const ghost = document.createElementNS(svgNamespace,'g');
  ghost.setAttribute('class','pdf-image-transform-preview');
  if (typeof image.opacity === 'number' && Number.isFinite(image.opacity)) {
    ghost.style.opacity = String(.82*Math.max(0,Math.min(1,image.opacity)));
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
  const handles = corners.map(corner=>{
    const handle = button(label(corner),()=>{},undefined,'pdf-image-transform-handle');
    handle.textContent = '';
    handle.dataset.pdfImageCorner = corner.join(',');
    handle.addEventListener('pointerdown',event=>begin(event,corner),{signal:band.signal});
    root.append(handle);
    return handle;
  });

  function paint(matrix: DOMMatrix, dragging = false) {
    root.toggleAttribute('data-pdf-image-dragging',dragging);
    const paper = (x:number,y:number) => band.onPaper(matrix.transformPoint({x,y}));
    const coordinates = corners.map(corner=>band.onPaper(matrix.transformPoint(localCorner(corner))));
    boundary.setAttribute('points',coordinates.map(point=>`${point.x*1000},${point.y*1000}`).join(' '));
    for (const [index,point] of coordinates.entries()) {
      handles[index]!.style.left = point.x*100+'%';
      handles[index]!.style.top = point.y*100+'%';
    }
    if (dragging && band.preview) {
      const topLeft=paper(0,1), topRight=paper(1,1), bottomLeft=paper(0,0);
      const values = [topRight.x-topLeft.x,topRight.y-topLeft.y,bottomLeft.x-topLeft.x,
        bottomLeft.y-topLeft.y,topLeft.x,topLeft.y].map(value=>value*1000);
      ghost.setAttribute('transform',`matrix(${values.join(' ')})`);
    }
  }
  paint(painted);
  let gesture: AbortController | undefined;

  function begin(event: PointerEvent, corner?: Corner) {
    if (event.button !== 0 || gesture || band.signal.aborted || !root.isConnected) return;
    if (corner) {
      event.preventDefault();
      event.stopPropagation();
    }
    const owner = new AbortController();
    gesture = owner;
    const signal = AbortSignal.any([owner.signal,band.signal]);
    const start = band.fromScreen(event.clientX,event.clientY);
    const grip = corner ? localCorner(corner) : {x:0,y:0};
    const gripOnPage = painted.transformPoint(grip);
    let dragging = false;

    function placement(next: PointerEvent): Placement {
      const point = band.fromScreen(next.clientX,next.clientY);
      const dx = point.x-start.x, dy = point.y-start.y;
      const delta = { x:next.shiftKey ? Math.round((gripOnPage.x+dx)/8)*8-gripOnPage.x : dx,
        y:next.shiftKey ? Math.round((gripOnPage.y+dy)/8)*8-gripOnPage.y : dy };
      if (!corner) {
        const translated = transformVector(pageToParent,delta);
        return { ...position, x:position.x+translated.x, y:position.y+translated.y };
      }
      const [u,v] = corner;
      const resized = transformVector(pageToImage,delta);
      const width = Math.max(1,position.width*(1+(u ? 1 : -1)*resized.x/visibleWidth));
      const height = Math.max(1,position.height*(1+(v ? 1 : -1)*resized.y/visibleHeight));
      const opposite = localCorner([u ? 0 : 1,v ? 0 : 1]);
      const anchor = original.transformPoint(opposite);
      const offset = placementMatrix({ ...position,x:0,y:0,width,height }).transformPoint(opposite);
      return { ...position, x:anchor.x-offset.x, y:anchor.y-offset.y, width, height };
    }
    const changed = (next: PointerEvent) => Math.hypot(next.clientX-event.clientX,next.clientY-event.clientY)>3;
    signal.addEventListener('abort',()=>{
      gesture = undefined;
      paint(painted);
    },{once:true});
    document.addEventListener('pointermove',next=>{
      if (next.pointerId !== event.pointerId || !dragging && !changed(next)) return;
      if (!dragging) window.getSelection()?.removeAllRanges();
      dragging = true;
      next.preventDefault();
      next.stopPropagation();
      paint(parent.multiply(placementMatrix(placement(next))),true);
    },{signal,capture:true});
    document.addEventListener('pointerup',next=>{
      if (next.pointerId !== event.pointerId) return;
      const commit = dragging || changed(next);
      if (corner || commit) {
        next.preventDefault();
        next.stopPropagation();
      }
      const result = commit ? placement(next) : undefined;
      owner.abort();
      if (result && Object.keys(position).some(key=>position[key as keyof Placement] !== result[key as keyof Placement])) apply(result);
    },{signal,capture:true});
    document.addEventListener('pointercancel',next=>{
      if (next.pointerId === event.pointerId) owner.abort();
    },{signal,capture:true});
    document.addEventListener('keydown',next=>{
      if (next.key !== 'Escape') return;
      if (dragging) {
        next.preventDefault();
        next.stopPropagation();
      }
      owner.abort();
    },{signal,capture:true});
    window.addEventListener('blur',()=>owner.abort(),{signal});
  }

  return { element:root, move:begin };
}
