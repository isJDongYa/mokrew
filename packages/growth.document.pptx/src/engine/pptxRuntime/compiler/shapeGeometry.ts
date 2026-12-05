import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { getOoxmlAttribute, ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DrawingGeometrySource } from '@mokrew/document/drawing/shape-geometry';
import { elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

type Syntax = ReturnType<typeof requiredShape>;

const attribute = (name: string) => ooxmlName('', name, '');

export function writePptxShapeGeometry(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, geometry: DrawingGeometrySource,
  guidesChanged: boolean, pointsChanged: boolean): void {
  const context = slideEditContext(entries, slideId);
  const authoredShape = requiredShape(context.slideRoot, shapeId);
  const { presentationml, drawingml } = context.inspection.profile;
  const raw = new WeakMap<Syntax, Syntax>();
  let shape: Syntax | undefined;
  processMarkupCompatibility(context.slideDocument, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true,
    onElement(source: Syntax, current: Syntax) {
      raw.set(current, source);
      if (source === authoredShape) shape = current;
    },
  });
  const properties = firstChildInNamespace(shape, 'spPr', presentationml);
  const container = firstChildInNamespace(properties, geometry.kind === 'custom' ? 'custGeom' : 'prstGeom', drawingml);
  if (!container) throw new Error('PPTX shape geometry is absent from the source slide: ' + shapeId);
  if (guidesChanged) writeGuides(raw, container, drawingml, geometry);
  if (pointsChanged) writePoints(raw, container, drawingml, geometry);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function writeGuides(raw: WeakMap<Syntax, Syntax>, container: Syntax, namespace: string, geometry: DrawingGeometrySource) {
  const authored = raw.get(container)!;
  const name = (local: string) => ooxmlName(authored.name.prefix, local, namespace);
  const active = firstChildInNamespace(container, 'avLst', namespace);
  const native = active ? raw.get(active)! : ooxmlElement(name('avLst'));
  if (!active) insertBeforeNamedChildren(authored, native, ['gdLst', 'ahLst', 'cxnLst', 'rect', 'pathLst']);
  const existing = elementChildrenInNamespace(active, 'gd', namespace);
  for (const guide of geometry.adjustments) {
    const index = existing.findIndex((element: Syntax) => getOoxmlAttribute(element, '', 'name') === guide.name);
    const [matched] = index >= 0 ? existing.splice(index, 1) : [];
    if (matched) setOoxmlAttribute(raw.get(matched), attribute('fmla'), guide.formula);
    else {
      const added = ooxmlElement(name('gd'));
      setOoxmlAttribute(added, attribute('name'), guide.name);
      setOoxmlAttribute(added, attribute('fmla'), guide.formula);
      native.children.push(added);
    }
  }
}

function writePoints(raw: WeakMap<Syntax, Syntax>, container: Syntax, namespace: string, geometry: DrawingGeometrySource) {
  const list = firstChildInNamespace(container, 'pathLst', namespace);
  const paths = elementChildrenInNamespace(list, 'path', namespace);
  for (const [pathIndex, path] of (geometry.source?.paths ?? []).entries()) {
    const steps = elementChildrenInNamespace(paths[pathIndex], undefined, namespace);
    for (const [stepIndex, step] of path.commands.entries()) {
      const active = steps[stepIndex];
      if (active?.name.localName !== step.kind) throw new Error('PPTX geometry command no longer matches the authored path');
      const points = elementChildrenInNamespace(active, 'pt', namespace);
      for (const [index, value] of step.points.entries()) {
        const point = points[index];
        if (!point) throw new Error('PPTX geometry point no longer matches the authored path');
        for (const axis of ['x', 'y'] as const) {
          const authored = getOoxmlAttribute(point, '', axis);
          if (value[axis] !== (authored ?? '')) setOoxmlAttribute(raw.get(point), attribute(axis), value[axis]);
        }
      }
    }
  }
}
