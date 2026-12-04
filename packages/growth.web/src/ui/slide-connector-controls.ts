import { element } from './dom.js';
import { numeric, object, officeLabel, records, stringValue } from './office-ribbon.js';
import type { Fields } from './office-ribbon.js';
import { slideShapeBounds, slideTargets, trackPointer } from './slide-canvas-controls.js';
import type { Workbench } from './web.js';

type Point = { x:number; y:number };
type Reference = { shapeId:string; index:number };
type Candidate = Point & Reference;
const svgNamespace = 'http://www.w3.org/2000/svg';

export function mountSlideConnectorHandles(app: Workbench, node: HTMLElement, canvas: HTMLElement, vector: SVGSVGElement,
  shape: Fields, slide: Fields, signal: AbortSignal,
  commit: (startConnection: Reference | null, endConnection: Reference | null) => void): void {
  const locks = object(shape.locks);
  if (locks.noMove || locks.noResize || locks.noRot || locks.noChangeAspect || locks.noEditPoints) return;
  const handles = element('div','office-slide-connector-handles');
  const own = stringValue(shape.id);
  const target = slideTargets(records(slide.elements));
  const group = target.find(entry => entry.shape.id === own)?.parent?.id;
  const siblings = target.filter(entry => entry.parent?.id === group && entry.shape.id !== own && entry.shape.hidden !== true);
  const connection = (data: unknown): Reference | null => {
    const link = object(data);
    return typeof link.shapeId === 'string' && typeof link.index === 'number' ? { shapeId:link.shapeId,index:link.index } : null;
  };
  const start = connection(shape.startConnection);
  const end = connection(shape.endConnection);
  const { width,height } = slideShapeBounds(shape);
  for (const edge of ['start','end'] as const) {
    const handle = element('button','office-slide-connector-handle');
    handle.type = 'button';
    handle.dataset.connectorEnd = edge;
    const label = edge === 'start' ? officeLabel(app,['连接线起点','Connector start']) : officeLabel(app,['连接线终点','Connector end']);
    handle.setAttribute('aria-label',label);
    handle.title = label;
    handle.addEventListener('pointerdown', event => {
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      const matrix = vector.getScreenCTM();
      if (!matrix || !node.parentElement) return;
      const opposite = (edge === 'start' ? new DOMPoint(width,height) : new DOMPoint(0,0)).matrixTransform(matrix);
      const frame = canvas.getBoundingClientRect();
      const candidates: Candidate[] = siblings.flatMap(({ shape:peer }) => {
        const id = stringValue(peer.id);
        const targetSvg = node.parentElement?.querySelector<SVGSVGElement>(
          ':scope > [data-slide-shape="' + CSS.escape(id) + '"] > .office-slide-geometry');
        const transform = targetSvg?.getScreenCTM();
        if (!transform) return [];
        return records(object(peer.geometry).connections).map((point,index) => {
          const at = new DOMPoint(numeric(point.x),numeric(point.y)).matrixTransform(transform);
          return { x:at.x,y:at.y,shapeId:id,index };
        });
      });
      if (!candidates.length) return;
      const overlay = element('div','office-slide-connector-sites');
      const guides = document.createElementNS(svgNamespace,'svg');
      guides.setAttribute('viewBox','0 0 ' + frame.width + ' ' + frame.height);
      const line = document.createElementNS(svgNamespace,'line');
      line.setAttribute('x1',String(opposite.x-frame.x));
      line.setAttribute('y1',String(opposite.y-frame.y));
      guides.append(line);
      overlay.append(guides);
      const dots = candidates.map(candidate => {
        const dot = element('span','office-slide-connection-site');
        dot.dataset.connectionShape = candidate.shapeId;
        dot.dataset.connectionSite = String(candidate.index);
        dot.style.left = (candidate.x-frame.x)/frame.width*100 + '%';
        dot.style.top = (candidate.y-frame.y)/frame.height*100 + '%';
        overlay.append(dot);
        return dot;
      });
      const nearest = (pointer: PointerEvent) => candidates.reduce<{ value:Candidate | undefined; distance:number }>((best,candidate) => {
        const distance = Math.hypot(pointer.clientX-candidate.x,pointer.clientY-candidate.y);
        return distance < best.distance ? { value:candidate,distance } : best;
      },{ value:undefined,distance:16 }).value;
      const paint = (pointer: PointerEvent) => {
        const chosen = nearest(pointer);
        const point = chosen ?? { x:pointer.clientX,y:pointer.clientY };
        line.setAttribute('x2',String(point.x-frame.x));
        line.setAttribute('y2',String(point.y-frame.y));
        dots.forEach((dot,index) => dot.classList.toggle('office-active-connection-site',candidates[index] === chosen));
      };
      paint(event);
      canvas.append(overlay);
      signal.addEventListener('abort',() => overlay.remove(),{ once:true });
      trackPointer(event,signal,paint,finish => {
        overlay.remove();
        const match = finish && nearest(finish);
        if (!match) return;
        const chosen = { shapeId:match.shapeId,index:match.index };
        commit(edge === 'start' ? chosen : start,edge === 'end' ? chosen : end);
      });
    },{ signal });
    handles.append(handle);
  }
  node.append(handles);
}
