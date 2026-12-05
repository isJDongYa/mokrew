import type { PptxPresentationSnapshot } from '../ast/model.js';
import { applyPptxAstCommand } from './presentationMutations.js';

type Point = { x:number; y:number };
type Box = Point & { width:number; height:number };
type Connection = { shapeId:string; index:number };
type Model = { id:string; type:string; bounds:Box; rotation?:number; flipHorizontal?:boolean; flipVertical?:boolean;
  locks?: Record<string,boolean>; geometry?: { connections?: Point[] }; startConnection?:Connection; endConnection?:Connection; children?:Model[] };
type Command = { slideId:string; shapeId:string; kind: string; startConnection?: Connection | null; endConnection?: Connection | null };
type Ast = PptxPresentationSnapshot<{ slides: readonly Slide[] }>;
type Slide = { id:string; partPath:string; elements:Model[] };
type Location = { shape:Model; siblings:Model[] };

function findLocation(elements: Model[], id: string): Location | undefined {
  for (const shape of elements) {
    if (shape.id === id) return { shape,siblings:elements };
    const nested = shape.children && findLocation(shape.children,id);
    if (nested) return nested;
  }
}
const findSlide = (ast: Ast, id: string): Slide | undefined => ast.presentation.slides.find((slide: Slide) => slide.id === id);
const movable = (shape: Model) => !shape.locks?.noMove && !shape.locks?.noResize && !shape.locks?.noRot &&
  !shape.locks?.noChangeAspect && !shape.locks?.noEditPoints;
const follows = (shape: Model, id: string) => shape.type === 'connector' && movable(shape) &&
  (shape.startConnection?.shapeId === id || shape.endConnection?.shapeId === id);
export function isPptxConnectorAnchorEdit(ast: Ast, command: Command): boolean {
  if (command.kind === 'presentation.setConnectorConnections') return true;
  if (command.kind !== 'presentation.setShapeTransform') return false;
  const slide = findSlide(ast,command.slideId);
  return !!slide && !!findLocation(slide.elements,command.shapeId)?.siblings.some(shape => follows(shape,command.shapeId));
}

function toParent(shape: Model, point: Point): Point {
  const { x,y,width,height } = shape.bounds;
  const angle = (shape.rotation ?? 0)*Math.PI/180;
  const a = (point.x-width*.5)*(shape.flipHorizontal ? -1 : 1);
  const b = (point.y-height*.5)*(shape.flipVertical ? -1 : 1);
  const cos = Math.cos(angle), sin = Math.sin(angle);
  return { x:x+width*.5+a*cos-b*sin, y:y+height*.5+a*sin+b*cos };
}

function attachment(siblings: Model[], connector: Model, reference: Connection | undefined | null): Point | undefined {
  if (!reference || reference.shapeId === connector.id || !Number.isSafeInteger(reference.index) || reference.index < 0) return;
  const target = siblings.find(shape => shape.id === reference.shapeId);
  const point = target?.geometry?.connections?.[reference.index];
  return target && point && toParent(target,point);
}
function fitConnector(connector: Model, siblings: Model[], start?: Connection | null, end?: Connection | null) {
  const first = attachment(siblings,connector,start) ?? toParent(connector,{ x:0,y:0 });
  const last = attachment(siblings,connector,end) ?? toParent(connector,{ x:connector.bounds.width,y:connector.bounds.height });
  return { bounds: { x:Math.round(Math.min(first.x,last.x)), y:Math.round(Math.min(first.y,last.y)),
    width:Math.max(1,Math.round(Math.abs(last.x-first.x))), height:Math.max(1,Math.round(Math.abs(last.y-first.y))) },
    rotation:0, flipHorizontal:first.x>last.x, flipVertical:first.y>last.y };
}


export function editPptxConnectorAnchors(ast: Ast, command: Command) {
  const slide = findSlide(ast, command.slideId);
  const location = slide && findLocation(slide.elements, command.shapeId);
  if (!slide || !location) throw new Error('PPTX connection object was not found');
  const { shape, siblings } = location;
  const changes: NonNullable<ReturnType<typeof applyPptxAstCommand>>[] = [];
  let current = ast;
  const apply = (edit: Record<string, unknown>) => {
    const change = applyPptxAstCommand(current, edit);
    if (change?.changed) {
      current = change.ast;
      changes.push(Object.freeze({ ...change, changedParts: Object.freeze([slide.partPath]) }));
    }
  };
  const refit = (connector: Model, frame: Model[], start?: Connection | null, end?: Connection | null) => {
    const next = fitConnector(connector, frame, start, end);
    const identical = Object.keys(next.bounds).every(key => next.bounds[key as keyof Box] === connector.bounds[key as keyof Box])
      && (connector.rotation ?? 0) === next.rotation
      && !!connector.flipHorizontal === next.flipHorizontal && !!connector.flipVertical === next.flipVertical;
    if (!identical) apply({ kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: connector.id, ...next });
  };

  if (command.kind === 'presentation.setConnectorConnections') {
    if (shape.type !== 'connector') throw new TypeError('Select a connector to attach its endpoints');
    if (!movable(shape)) throw new Error('The connector endpoints are locked');
    const { startConnection, endConnection } = command;
    for (const reference of [startConnection, endConnection]) {
      if (reference !== null && !attachment(siblings, shape, reference)) {
        throw new RangeError('Choose a valid connection site on a shape in the connector’s group');
      }
    }
    apply(command);
    refit(shape, siblings, startConnection, endConnection);
  } else {
    apply(command);
    if (changes.length) {
      const moved = findLocation(findSlide(current, slide.id)!.elements, shape.id)!;
      for (const connector of moved.siblings.filter(item => follows(item, shape.id))) {
        refit(connector, moved.siblings, connector.startConnection, connector.endConnection);
      }
    }
  }
  return { ast: current, changes };
}
