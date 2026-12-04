import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry-core';
import { element } from './dom.js';
import { numeric, object, officeLabel, records } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { slideShapeBounds, trackPointer } from './slide-canvas-controls.js';
import type { Workbench } from './web.js';

const editable = new Set(['moveTo','lnTo','quadBezTo','cubicBezTo']);
type PointChange = { path: number; step: number; point: number; x?: number; y?: number };

export async function mountSlidePathPoints(app: Workbench, node: HTMLElement, vector: SVGSVGElement, shape: Fields,
  signal: AbortSignal, commit: (change: PointChange) => void): Promise<void> {
  const { width,height } = slideShapeBounds(shape);
  const model = object(shape.geometry) as DrawingGeometrySource;
  if (!(width > 0 && height > 0 && model.kind === 'custom' && model.source) || object(shape.locks).noEditPoints === true) return;
  const source = model.source;
  const { resolveDrawingShapeGeometry } = await import('@mokrew/document/drawing/shape-geometry-core');
  if (signal.aborted || node.querySelector(':scope > .office-slide-path-points')) return;
  const artwork = [...vector.querySelectorAll<SVGPathElement>(':scope > path')];
  const authored = artwork.map(path => path.getAttribute('d') ?? '');
  const controls = element('div','office-slide-path-points');

  for (const path of records(object(shape.geometry).paths)) {
    const index = numeric(path.index);
    const sx = numeric(path.width) / width;
    const sy = numeric(path.height) / height;
    if (!Number.isFinite(sx) || !Number.isFinite(sy) || !sx || !sy) continue;
    for (const item of records(path.points)) {
      if (typeof item.kind !== 'string' || !editable.has(item.kind)) continue;
      const id = { path:index, step:numeric(item.step), point:numeric(item.point) };
      const handle = element('button','office-slide-path-point');
      handle.type = 'button';
      handle.dataset.pathPoint = [index,id.step,id.point].join(':');
      if (item.control === true) handle.classList.add('office-slide-bezier-control');
      const label = item.control === true ? officeLabel(app,['曲线控制点','Curve control point'])
        : officeLabel(app,['路径顶点','Path point']);
      handle.setAttribute('aria-label',label + ' ' + [index,id.step,id.point].map(value => value+1).join('.'));
      const place = (x: number,y: number) => {
        handle.style.left = x/width*100 + '%';
        handle.style.top = y/height*100 + '%';
      };
      const initial = { x:numeric(item.x), y:numeric(item.y) };
      const position = (point: { x:number; y:number }): PointChange => {
        const x = Math.round(point.x*sx);
        const y = Math.round(point.y*sy);
        return { ...id, ...(x === Math.round(numeric(item.nativeX)) ? {} : { x }),
          ...(y === Math.round(numeric(item.nativeY)) ? {} : { y }) };
      };
      const apply = (point: { x:number; y:number }) => {
        const values = position(point);
        if (values.x !== undefined || values.y !== undefined) commit(values);
      };
      place(initial.x,initial.y);
      handle.addEventListener('pointerdown', start => {
        if (start.button !== 0) return;
        start.preventDefault();
        start.stopPropagation();
        handle.focus({ preventScroll:true });
        const inverse = vector.getScreenCTM()?.inverse();
        if (!inverse) return;
        const offset = new DOMPoint(start.clientX,start.clientY).matrixTransform(inverse);
        const draft = structuredClone(source);
        const native = draft.paths[index]?.commands[id.step]?.points[id.point];
        if (!native) return;
        const original = { ...native };
        const toLocal = (event: PointerEvent) => {
          const value = new DOMPoint(event.clientX,event.clientY).matrixTransform(inverse);
          return { x:initial.x+value.x-offset.x, y:initial.y+value.y-offset.y };
        };
        let frame = 0;
        let moved = false;
        trackPointer(start,signal,move => {
          if (!moved && Math.hypot(move.clientX-start.clientX,move.clientY-start.clientY) < 2) return;
          moved = true;
          cancelAnimationFrame(frame);
          frame = requestAnimationFrame(() => {
            if (signal.aborted) return;
            const point = toLocal(move);
            const values = position(point);
            native.x = values.x === undefined ? original.x : String(values.x);
            native.y = values.y === undefined ? original.y : String(values.y);
            const updated = resolveDrawingShapeGeometry({ ...model, source:draft },width,height);
            if ('paths' in updated) artwork.forEach((path,at) => path.setAttribute('d',updated.paths[at]?.d ?? ''));
            place(point.x,point.y);
          });
        },finish => {
          cancelAnimationFrame(frame);
          artwork.forEach((path,at) => path.setAttribute('d',authored[at]!));
          place(initial.x,initial.y);
          if (finish && moved) apply(toLocal(finish));
        });
      },{ signal });
      handle.addEventListener('keydown', event => {
        const shift = { ArrowLeft:[-1,0], ArrowRight:[1,0], ArrowUp:[0,-1], ArrowDown:[0,1] }[event.key];
        if (!shift) return;
        event.preventDefault();
        event.stopPropagation();
        const multiplier = event.shiftKey ? 10 : 1;
        apply({ x:initial.x+shift[0]!*width/100*multiplier, y:initial.y+shift[1]!*height/100*multiplier });
      },{ signal });
      controls.append(handle);
    }
  }
  if (controls.childElementCount) node.append(controls);
}
