import { createRequire } from 'node:module';
import type { Path2D as NativePath } from '@napi-rs/canvas';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { allDescendants, assertShapeUnlocked, ensureShapeProperties, findParent, requiredShape, slideEditContext, transformElement } from '../presentation/editorXmlSupport.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

type Canvas = typeof import('@napi-rs/canvas');
type Box = { x:number; y:number; width:number; height:number };
type Shape = { id:string; type:string; textBox?: boolean; bounds:Box; rotation?:number;
  flipHorizontal?:boolean; flipVertical?:boolean; geometry?: { paths?: { d:string; fill:string }[] }; children?: Shape[] };
type Command = { kind:'presentation.mergeShapes'; slideId:string; shapeIds:string[]; operation:'union' | 'intersect' | 'subtract' };
type Xml = ReturnType<typeof requiredShape>;
type Contour = { kind:'moveTo' | 'lnTo' | 'quadBezTo' | 'cubicBezTo' | 'close'; values:number[] };
const require = createRequire(import.meta.url);
const emuPerPoint = 12700;

function findModel(shapes: Shape[], id: string): Shape | undefined {
  for (const shape of shapes) {
    if (shape.id === id) return shape;
    const member = shape.children && findModel(shape.children,id);
    if (member) return member;
  }
}

function shapeArea(canvas: Canvas, shape: Shape): NativePath {
  const { x,y,width,height } = shape.bounds;
  const radians = (shape.rotation ?? 0) * Math.PI / 180;
  const cos = Math.cos(radians), sin = Math.sin(radians);
  const fx = shape.flipHorizontal ? -1 : 1, fy = shape.flipVertical ? -1 : 1;
  const a = cos*fx, b = sin*fx, c = -sin*fy, d = cos*fy;
  const transform = { a:a/emuPerPoint, b:b/emuPerPoint, c:c/emuPerPoint, d:d/emuPerPoint,
    e:(x+width/2-a*width/2-c*height/2)/emuPerPoint, f:(y+height/2-b*width/2-d*height/2)/emuPerPoint };
  const paths = shape.geometry?.paths?.filter(path => path.fill !== 'none' && path.d);
  if (!paths?.length) throw new Error('The selected shape has no area to combine: ' + shape.id);
  return paths.map(path => new canvas.Path2D(path.d).transform(transform))
    .reduce((left,right) => left.op(right,canvas.PathOp.Union)).asWinding();
}

function skiaDrawingContours(svg: string): Contour[] {
  const lexer = /[A-Z]|[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?|[\s,]+/gyu;
  const tokens: string[] = [];
  while (lexer.lastIndex < svg.length) {
    const token = lexer.exec(svg)?.[0];
    if (!token || tokens.length > 150_000) throw new Error('Native combined path has unsupported coordinates');
    if (!/^[\s,]/u.test(token)) tokens.push(token);
  }
  const arity = { M:2, L:2, H:1, V:1, Q:4, C:6, Z:0 } as const;
  const types = { M:'moveTo', L:'lnTo', H:'lnTo', V:'lnTo', Q:'quadBezTo', C:'cubicBezTo', Z:'close' } as const;
  type Step = keyof typeof arity;
  let step: Step | undefined;
  let origin = [0,0];
  let end = [0,0];
  const result: Contour[] = [];
  for (let offset=0; offset<tokens.length;) {
    const token = tokens[offset]!;
    if (Object.hasOwn(arity,token)) { step = token as Step; offset++ }
    if (!step || result.length === 0 && step !== 'M') throw new Error('Native combined path has an unsupported command');
    const count = arity[step];
    let values = tokens.slice(offset,offset+count).map(Number);
    if (values.length !== count || values.some(value => !Number.isFinite(value))) throw new Error('Malformed native combined path');
    offset += count;
    if (step === 'H') values = [values[0]!,end[1]!];
    if (step === 'V') values = [end[0]!,values[0]!];
    result.push({ kind:types[step],values });
    end = step === 'Z' ? origin : values.slice(-2);
    if (step === 'M') { origin = end; step = 'L' }
    if (step === 'Z') step = undefined;
  }
  return result;
}

function putGeometry(properties: Xml, a: string, profile: ReturnType<typeof slideEditContext>['inspection']['profile'],
  bounds: Box, contours: Contour[]): void {
  type Attribute = { name: ReturnType<typeof ooxmlName>; value:string };
  const attr = (name: string,value: string | number): Attribute => ({ name:ooxmlName('',name,''), value:String(value) });
  const namespace = { name:ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns), value:a };
  const element = (name:string, attributes:Attribute[] = [], children:Xml[] = []) =>
    ({ kind:'element', name:ooxmlName('a',name,a),attributes,children });
  const path = element('path',[attr('w',bounds.width),attr('h',bounds.height),attr('fill','norm')]);
  for (const { kind,values } of contours) {
    const points: Xml[] = [];
    for (let index=0; index<values.length; index+=2) {
      points.push(element('pt',[attr('x',Math.round(values[index]!*emuPerPoint)-bounds.x),
        attr('y',Math.round(values[index+1]!*emuPerPoint)-bounds.y)]));
    }
    path.children.push(element(kind,[],points));
  }
  const geometry = element('custGeom',[namespace],[
    element('avLst'),element('gdLst'),element('ahLst'),element('cxnLst'),
    element('rect',[attr('l','l'),attr('t','t'),attr('r','r'),attr('b','b')]),
    element('pathLst',[],[path]),
  ]);
  const xfrm = transformElement(bounds,profile);
  setOoxmlAttribute(xfrm,namespace.name,namespace.value);
  const existing = new Set(['xfrm','prstGeom','custGeom']);
  properties.children = [xfrm,geometry,...properties.children.filter((child: Xml) =>
    child.kind !== 'element' || child.name.namespaceUri !== a || !existing.has(child.name.localName))];
}

export function editPptxMergeShapes(previous: Map<string,Uint8Array>, ast: ReturnType<typeof parsePptxPresentationAst>, command: Command) {
  const ids = command.shapeIds;
  if (!Array.isArray(ids) || ids.length < 2 || new Set(ids).size !== ids.length
    || !['union','intersect','subtract'].includes(command.operation)) throw new TypeError('Invalid shape merge operation');
  const entries = new Map(previous);
  const context = slideEditContext(entries,command.slideId);
  const slide = ast.presentation.slides.find((item: { id:string; elements:Shape[] }) => item.id === command.slideId);
  if (!slide) throw new Error('PPTX slide was not found');
  const source = ids.map(id => requiredShape(context.slideRoot,id));
  const parent = findParent(context.slideRoot,source[0]);
  if (!parent || source.some(shape => shape.name.localName !== 'sp' || findParent(context.slideRoot,shape) !== parent)) {
    throw new Error('Select ordinary shapes in the same slide layer or group');
  }
  for (const shape of source) for (const lock of ['noMove','noResize','noEditPoints','noChangeShapeType']) {
    assertShapeUnlocked(shape,lock,'shape merge');
  }
  const allIds = new Set(ids);
  const removed = new Set(ids.slice(1));
  const referenced = allDescendants(context.slideRoot).some((node:Xml) => {
    if (['stCxn','endCxn'].includes(node.name.localName)) return allIds.has(getOoxmlAttribute(node,'','id'));
    return node.name.localName === 'spTgt' && removed.has(getOoxmlAttribute(node,'','spid'));
  });
  if (referenced) throw new Error('Disconnect attached connectors or move effects from the other selected shapes before merging');

  const models = ids.map(id => {
    const shape = findModel(slide.elements,id);
    if (!shape || shape.type !== 'shape' || shape.textBox || !(shape.bounds.width > 0 && shape.bounds.height > 0)) {
      throw new Error('The selected object does not have a mergeable shape geometry: ' + id);
    }
    return shape;
  });
  const canvas = require('@napi-rs/canvas') as Canvas;
  const ops = { union:canvas.PathOp.Union,intersect:canvas.PathOp.Intersect,subtract:canvas.PathOp.Difference };
  const merged = models.map(shape => shapeArea(canvas,shape)).reduce((left,right) => left.op(right,ops[command.operation])).asWinding();
  const [left,top,right,bottom] = merged.computeTightBounds();
  const svg = merged.toSVGString();
  if (!svg || ![left,top,right,bottom].every(Number.isFinite) || !(right>left && bottom>top)) {
    throw new Error('The selected shapes do not produce a nonempty area');
  }
  const x = Math.floor(left*emuPerPoint), y = Math.floor(top*emuPerPoint);
  const bounds = { x,y,width:Math.max(1,Math.ceil(right*emuPerPoint)-x),height:Math.max(1,Math.ceil(bottom*emuPerPoint)-y) };
  const profile = context.inspection.profile;
  const first = source[0];
  putGeometry(ensureShapeProperties(first,profile),profile.drawingml,profile,bounds,skiaDrawingContours(svg));
  const others = new Set(source.slice(1));
  parent.children = parent.children.filter((child: Xml) => !others.has(child));
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...next.meta, dirtyState:'modified' });
  const nodeIds = Object.freeze(ids.map(id => 'pptx:shape:' + command.slideId + ':' + id));
  return {
    entries, ast:Object.freeze({ ...next,meta,dirtyNodeIds:nodeIds,presentation:Object.freeze({ ...next.presentation,meta }) }),
    result:Object.freeze({
      changed:true, changedNodeIds:nodeIds, changedParts:Object.freeze([context.slide.partPath]),
      structuralChanges:Object.freeze([Object.freeze({ kind:'property',nodeId:nodeIds[0],property:'geometry' }),
        ...nodeIds.slice(1).map(nodeId => Object.freeze({ kind:'delete',nodeId }))]),
      inverse:Object.freeze({ kind:'pptx.internal.restore',commandKind:command.kind }),
    }),
  };
}
