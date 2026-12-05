import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { drawingShapeHandleAxes, readDrawingShapeGeometry } from '@mokrew/document/drawing/shape-geometry';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { assertShapeUnlocked, elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren,
  requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';

type Element = { id: string; bounds: { width: number; height: number }; children?: Element[] };
type Adjustment = { kind: 'presentation.setShapeAdjustment'; slideId: string; shapeId: string; handle: number; values: Record<string,number> };
type PathPoint = { kind: 'presentation.setShapePathPoint'; slideId: string; shapeId: string;
  path: number; step: number; point: number; x?: number; y?: number };
type Change = Adjustment | PathPoint;
const editableSteps = new Set(['moveTo','lnTo','quadBezTo','cubicBezTo']);
function shapeBounds(elements: Element[], id: string): Element['bounds'] | undefined {
  for (const element of elements) {
    if (element.id === id) return element.bounds;
    const nested = element.children && shapeBounds(element.children,id);
    if (nested) return nested;
  }
}
const raw = (name: string) => ooxmlName('',name,'');
function adjust(properties: Parameters<typeof readDrawingShapeGeometry>[0], bounds: Element['bounds'] | undefined,
  a: string, command: Adjustment): boolean {
  const geometry = bounds && readDrawingShapeGeometry(properties,bounds.width,bounds.height);
  const handle = command.handle;
  const values = command.values;
  if (!geometry || !bounds || !Number.isSafeInteger(handle) || handle < 0
    || !values || typeof values !== 'object' || Array.isArray(values)) throw new TypeError('Invalid shape adjustment');
  const axes = drawingShapeHandleAxes(geometry,bounds.width,bounds.height,handle);
  const proposed = Object.entries(values);
  for (const [name,value] of proposed) {
    if (!axes.some(axis => axis.name === name) || !Number.isSafeInteger(value)) throw new TypeError('Invalid native shape adjustment: ' + name);
  }
  const nextGeometry = { ...geometry, adjustments: [...geometry.adjustments,
    ...proposed.map(([name,value]) => ({ name, formula: 'val ' + value }))] };
  const constrained = drawingShapeHandleAxes(nextGeometry,bounds.width,bounds.height,handle);
  const updates = proposed.filter(([name,value]) => {
    const axis = constrained.find(item => item.name === name);
    if (!axis || value < axis.min || value > axis.max) {
      throw new RangeError('Value is outside the native shape adjustment range: ' + name);
    }
    return value !== axes.find(item => item.name === name)?.current;
  });
  if (!updates.length) return false;
  const container = firstChildInNamespace(properties,'custGeom',a) ?? firstChildInNamespace(properties,'prstGeom',a);
  if (!container) throw new Error('PPTX shape does not have native adjustable geometry');
  const declare = { name: ooxmlName('xmlns','a',OOXML_NAMESPACE.xmlns), value: a };
  let adjustmentList = firstChildInNamespace(container,'avLst',a);
  if (!adjustmentList) {
    adjustmentList = { kind:'element', name:ooxmlName('a','avLst',a), attributes:[declare], children:[] };
    insertBeforeNamedChildren(container,adjustmentList,['gdLst','ahLst','cxnLst','rect','pathLst']);
  }
  for (const [name,value] of updates) {
    const existing = elementChildrenInNamespace(adjustmentList,'gd',a).find((node: Parameters<typeof getOoxmlAttribute>[0]) => getOoxmlAttribute(node,'','name') === name);
    if (existing) setOoxmlAttribute(existing,raw('fmla'),'val ' + value);
    else adjustmentList.children.push({ kind:'element', name:ooxmlName('a','gd',a), children:[],
      attributes:[declare,{ name:raw('name'),value:name },{ name:raw('fmla'),value:'val ' + value }],
    });
  }
  return true;
}

function movePoint(properties: Parameters<typeof readDrawingShapeGeometry>[0], a: string, command: PathPoint): boolean {
  if (![command.path,command.step,command.point].every(index => Number.isSafeInteger(index) && index >= 0)) {
    throw new TypeError('Invalid native DrawingML path point');
  }
  const geometry = firstChildInNamespace(properties,'custGeom',a);
  const paths = elementChildrenInNamespace(firstChildInNamespace(geometry,'pathLst',a),'path',a);
  const step = elementChildrenInNamespace(paths[command.path],undefined,a)[command.step];
  const point = step && editableSteps.has(step.name.localName) ? elementChildrenInNamespace(step,'pt',a)[command.point] : undefined;
  if (!point) throw new Error('PPTX freeform path point was not found');
  const coordinates = [['x',command.x], ['y',command.y]] as const;
  let changed = false;
  for (const [axis,value] of coordinates) {
    if (value === undefined) continue;
    if (!Number.isSafeInteger(value) || Math.abs(value) > 27273042316900) throw new RangeError('PPTX path point is out of range');
    const previous = getOoxmlAttribute(point,'',axis);
    if (previous === String(value)) continue;
    setOoxmlAttribute(point,raw(axis),String(value));
    changed = true;
  }
  return changed;
}

export function editPptxShapeGeometry(previous: Map<string, Uint8Array>, ast: ReturnType<typeof parsePptxPresentationAst>, command: Change) {
  const entries = new Map(previous);
  const context = slideEditContext(entries,command.slideId);
  const shape = requiredShape(context.slideRoot,command.shapeId);
  const adjustment = command.kind === 'presentation.setShapeAdjustment';
  assertShapeUnlocked(shape,adjustment ? 'noAdjustHandles' : 'noEditPoints',adjustment ? 'shape adjustment' : 'path point editing');
  const slide = ast.presentation.slides.find((item: { id: string; elements: Element[] }) => item.id === command.slideId);
  const bounds = slide && shapeBounds(slide.elements,command.shapeId);
  const { profile } = context.inspection;
  const properties = firstChildInNamespace(shape,'spPr',profile.presentationml);
  const changed = adjustment ? adjust(properties,bounds,profile.drawingml,command) : movePoint(properties,profile.drawingml,command);
  if (!changed) return { entries: previous, ast, result: Object.freeze({ changed: false, changedNodeIds: [] }) };
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
  validatePptxPackageForSave(entries);
  const next = parsePptxPresentationAst(entries);
  const meta = createNodeMeta({ ...next.meta, dirtyState: 'modified' });
  const nodeId = 'pptx:shape:' + command.slideId + ':' + command.shapeId;
  const ids = Object.freeze([nodeId]);
  return {
    entries, ast: Object.freeze({ ...next, meta, dirtyNodeIds: ids, presentation: Object.freeze({ ...next.presentation, meta }) }),
    result: Object.freeze({
      changed: true, changedNodeIds: ids, changedParts: Object.freeze([context.slide.partPath]),
      structuralChanges: Object.freeze([Object.freeze({ kind: 'property', nodeId, property: 'geometry' })]),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}
