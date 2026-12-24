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
import { itemAt } from '@mokrew/contracts/field-values';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { getOoxmlAttribute, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import type { GeometryDefinition } from '@mokrew/document/drawing/shape-geometry';
import type { PptxShapeMergeWrite } from '../ast/mergeShapes.js';
import { pptxLocalReferenceId } from '../ast/timingReferences.js';
import { allDescendants, ensureShapeProperties, findParent, firstChildInNamespace, requiredShape, slideEditContext,
  transformElement } from '../presentation/editorXmlSupport.js';

type Syntax = ReturnType<typeof requiredShape>;
type Attribute = { name: ReturnType<typeof ooxmlName>; value: string };
const transformSuccessors = ['prstGeom', 'custGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill',
  'ln', 'effectLst', 'effectDag', 'scene3d', 'sp3d', 'extLst'];

export function writePptxMergedShapeGeometry(entries: Map<string, Uint8Array>, edit: PptxShapeMergeWrite): void {
  const context = slideEditContext(entries, edit.slideId);
  const { drawingml, presentationml } = context.inspection.profile;
  const authored = edit.sourceIds.map(id => requiredShape(context.slideRoot, id));
  const projected = new WeakMap<Syntax, Syntax>();
  const raw = new WeakMap<Syntax, Syntax>();
  const projection = processMarkupCompatibility(context.slideDocument, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true,
    onElement(source: Syntax, effective: Syntax) { projected.set(source, effective); raw.set(effective, source) },
  });
  const tree = projection.children.find((node): node is Syntax => node.kind === 'element');
  const shapes = authored.map(shape => projected.get(shape));
  const shape = shapes[0];
  const parent = shape && findParent(tree, shape);
  if (edit.sourceIds[0] !== edit.shapeId || !parent || shapes.some(item => item?.name.localName !== 'sp' || findParent(tree, item) !== parent)) {
    throw new Error('Select ordinary shapes in the same slide layer or group');
  }
  const selected = new Set(edit.sourceIds.map(pptxLocalReferenceId));
  if (allDescendants(context.slideRoot).some((node: Syntax) => node.name.namespaceUri === drawingml
    && ['stCxn', 'endCxn'].includes(node.name.localName) && selected.has(pptxLocalReferenceId(getOoxmlAttribute(node, '', 'id'))))) {
    throw new Error('Disconnect attached connectors or move effects from the other selected shapes before merging');
  }

  const current = firstChildInNamespace(shape, 'spPr', presentationml);
  const props = current ? raw.get(current) : ensureShapeProperties(itemAt(authored, 0), context.inspection.profile);
  if (!props) throw new Error('PPTX authored shape properties no longer exist');
  const transform = transformElement(edit.bounds, context.inspection.profile);
  setOoxmlAttribute(transform, ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), drawingml);
  replaceOrInsert(props, current, raw, drawingml, ['xfrm'], transform, transformSuccessors);
  replaceOrInsert(props, current, raw, drawingml, ['prstGeom', 'custGeom'], geometryMarkup(edit.geometry, drawingml), transformSuccessors.slice(2));
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function replaceOrInsert(props: Syntax, effective: Syntax | undefined, raw: WeakMap<Syntax, Syntax>, namespace: string,
  names: readonly string[], replacement: Syntax, before: readonly string[]): void {
  const children = effective?.children.filter((node): node is Syntax => node.kind === 'element' && node.name.namespaceUri === namespace) ?? [];
  const selected = children.find((node: Syntax) => names.includes(node.name.localName));
  if (selected) {
    const source = raw.get(selected);
    const parent = findParent(props, source);
    if (!parent || !source) throw new Error('PPTX authored shape property no longer exists');
    parent.children.splice(parent.children.indexOf(source), 1, replacement);
    return;
  }
  const next = children.find((node: Syntax) => before.includes(node.name.localName));
  let target = next && raw.get(next);
  while (target) {
    const parent = findParent(props, target);
    if (!parent || parent === props) break;
    target = parent;
  }
  const index = target ? props.children.indexOf(target) : -1;
  if (index < 0) props.children.push(replacement);
  else props.children.splice(index, 0, replacement);
}

function geometryMarkup(geometry: GeometryDefinition, namespace: string) {
  const name = (local: string) => ooxmlName('a', local, namespace);
  const attr = (local: string, value: string): Attribute => ({ name: ooxmlName('', local, ''), value });
  const element = (local: string, attributes: Attribute[] = [], children: Syntax[] = []): Syntax =>
    ({ kind: 'element', name: name(local), attributes, children });
  const rect = geometry.textRectangle;
  if (!rect) throw new Error('PPTX merged geometry has no text rectangle');
  const paths = geometry.paths.map(path => element('path', [
    ...(path.width !== undefined ? [attr('w', path.width)] : []),
    ...(path.height !== undefined ? [attr('h', path.height)] : []),
    ...(path.fill !== undefined ? [attr('fill', path.fill)] : []),
  ],
    path.commands.map(step => element(step.kind, [], step.points.map(point => element('pt', [attr('x', point.x), attr('y', point.y)]))))));
  return element('custGeom', [{ name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: namespace }], [
    element('avLst'), element('gdLst'), element('ahLst'), element('cxnLst'),
    element('rect', Object.entries(rect).map(([side, value]) => attr(side, value))), element('pathLst', [], paths),
  ]);
}
