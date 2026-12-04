import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { applyPptxShapeTransformEdit } from '../presentation/editorTextTransition.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { applyPptxAstCommand, parsePptxPresentationAst } from './presentationAst.js';
import { materializePptxPresentationAst } from './presentationMaterializer.js';

type Point = { x:number; y:number };
type Box = Point & { width:number; height:number };
type Connection = { shapeId:string; index:number };
type Model = { id:string; type:string; bounds:Box; rotation?:number; flipHorizontal?:boolean; flipVertical?:boolean;
  locks?: Record<string,boolean>; geometry?: { connections?: Point[] }; startConnection?:Connection; endConnection?:Connection; children?:Model[] };
type Command = { slideId:string; shapeId:string; kind: string; startConnection?: Connection | null; endConnection?: Connection | null };
type Ast = ReturnType<typeof parsePptxPresentationAst>;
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

export function editPptxConnectorAnchors(previous: Map<string, Uint8Array>, ast: Ast, command: Command) {
  let entries = new Map(previous);
  const slide = findSlide(ast,command.slideId);
  const picked = slide && findLocation(slide.elements,command.shapeId);
  if (!slide || !picked) throw new Error('PPTX connection object was not found');
  const { shape,siblings } = picked;
  const shapeIds = [shape.id];
  if (command.kind === 'presentation.setConnectorConnections') {
    if (shape.type !== 'connector') throw new TypeError('Select a connector to attach its endpoints');
    if (!movable(shape)) throw new Error('The connector endpoints are locked');
    const { startConnection, endConnection } = command;
    for (const connection of [startConnection,endConnection]) {
      if (connection !== null && !attachment(siblings,shape,connection)) {
        throw new RangeError('Choose a valid connection site on a shape in the connector’s group');
      }
    }
    const updated = applyPptxAstCommand(ast,command);
    const transform = fitConnector(shape,siblings,startConnection,endConnection);
    const same = Object.entries(transform.bounds).every(([key,value]) => shape.bounds[key as keyof Box] === value)
      && !(shape.rotation ?? 0) && !!shape.flipHorizontal === transform.flipHorizontal && !!shape.flipVertical === transform.flipVertical;
    if (!updated?.changed && same) return { entries:previous,ast,result:Object.freeze({ changed:false,changedNodeIds:[] }) };
    if (updated?.changed) entries = materializePptxPresentationAst(updated.ast,previous);
    if (!same) applyPptxShapeTransformEdit(entries,{ ...command, ...transform });
  } else {
    const edit = applyPptxAstCommand(ast,command);
    if (!edit?.changed) return { entries: previous,ast,result:Object.freeze({ changed:false,changedNodeIds:[] }) };
    entries = materializePptxPresentationAst(edit.ast,previous);
    const moved = findLocation(findSlide(edit.ast,slide.id)!.elements,shape.id)!;
    for (const connector of moved.siblings.filter(item => follows(item,shape.id))) {
      applyPptxShapeTransformEdit(entries,{ ...command,shapeId:connector.id,
        ...fitConnector(connector,moved.siblings,connector.startConnection,connector.endConnection) });
      shapeIds.push(connector.id);
    }
  }
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...next.meta,dirtyState:'modified' });
  const ids = Object.freeze(shapeIds.map(id => 'pptx:shape:' + slide.id + ':' + id));
  return { entries,ast:Object.freeze({ ...next,meta,dirtyNodeIds:ids,presentation:Object.freeze({ ...next.presentation,meta }) }),
    result:Object.freeze({ changed:true,changedNodeIds:ids,changedParts:Object.freeze([slide.partPath]),
      structuralChanges:Object.freeze(ids.map(nodeId => Object.freeze({ kind:'property',nodeId,
        property:command.kind === 'presentation.setConnectorConnections' ? 'connections' : 'transform' }))),
      inverse:Object.freeze({ kind:'pptx.internal.restore',commandKind:command.kind }),
    }),
  };
}
