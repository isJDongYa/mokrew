// @ts-nocheck
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  attribute, directShapeIdentity, elementChildren, ensureChild, ensureTransform, findParent,
  firstChildInNamespace, requiredShape, slideEditContext, transformElement,
} from '../presentation/editorXmlSupport.js';
import { relationshipReferences } from '../presentation/editorSlideLifecycle.js';

const compatibility = OOXML_NAMESPACE.markupCompatibility;
const xmlns = (prefix, uri) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: uri });
const attr = (name, value) => ({ name: ooxmlName('', name, ''), value: String(value) });

/** Compile a semantic reparenting event without replacing the moved drawing markup. */
export function writePptxDrawingGroup(entries, edit) {
  const context = slideEditContext(entries, edit.slideId);
  const { slideRoot, inspection: { profile } } = context;
  const parent = edit.parentId ? requiredShape(slideRoot, edit.parentId)
    : firstChildInNamespace(firstChildInNamespace(slideRoot, 'cSld', profile.presentationml), 'spTree', profile.presentationml);
  if (!parent) throw new Error('PPTX group has no drawing parent');
  const relations = edit.kind === 'groupDrawing' ? group(slideRoot, parent, profile, edit)
    : ungroup(slideRoot, parent, profile, edit);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  return relations;
}

function group(root, parent, profile, { shapeId, name, bounds, memberIds, transforms }) {
  const selected = new Map(memberIds.map(id => {
    const shape = requiredShape(root, id);
    return [id, drawingSlot(root, parent, shape)];
  }));
  for (const transform of transforms) {
    writeEquivalentTransforms(selected.get(transform.shapeId).drawings, profile, transform);
  }
  const take = new Set([...selected.values()].map(item => item.slot));
  const members = parent.children.filter(child => take.has(child));
  if (members.length !== memberIds.length) throw new Error('PPTX drawing group members no longer share the recorded parent');
  const p = profile.presentationml, a = profile.drawingml;
  const presentation = (key, attributes = [], children = []) => ooxmlElement(ooxmlName('p', key, p), attributes, children);
  const drawing = (key, attributes) => ooxmlElement(ooxmlName('a', key, a), attributes);
  const transform = transformElement(bounds, profile);
  transform.children.push(drawing('chOff', [attr('x', bounds.x), attr('y', bounds.y)]),
    drawing('chExt', [attr('cx', bounds.width), attr('cy', bounds.height)]));
  const native = presentation('grpSp', [xmlns('p', p), xmlns('a', a)], [
    presentation('nvGrpSpPr', [], [
      presentation('cNvPr', [attr('id', shapeId), attr('name', name)]),
      presentation('cNvGrpSpPr'), presentation('nvPr'),
    ]),
    presentation('grpSpPr', [], [transform]),
    ...members,
  ]);
  const last = members.at(-1);
  parent.children = parent.children.flatMap(child => child === last ? [native] : take.has(child) ? [] : [child]);
  return [];
}

function ungroup(root, parent, profile, { shapeId, transforms }) {
  const group = requiredShape(root, shapeId);
  if (group.name.localName !== 'grpSp' || !parent.children.includes(group)) {
    throw new Error('PPTX group structure has no direct authored drawing parent');
  }
  const moved = new Set();
  const relationships = relationshipReferences(group);
  const declarations = group.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns);
  for (const transform of transforms) {
    const { slot, drawings } = drawingSlot(root, group, requiredShape(root, transform.shapeId));
    writeEquivalentTransforms(drawings, profile, transform);
    for (const { name, value } of declarations) {
      if (!slot.attributes.some(attribute => attribute.name.qualifiedName === name.qualifiedName)) setOoxmlAttribute(slot, name, value);
    }
    moved.add(slot);
  }
  const groupProperties = new Set(['nvGrpSpPr', 'grpSpPr', 'extLst']);
  if (elementChildren(group).some(child => !moved.has(child)
      && (child.name.namespaceUri !== profile.presentationml || !groupProperties.has(child.name.localName)))) {
    throw new Error('PPTX group has an unsupported authored drawing that cannot be removed safely');
  }
  const entries = group.children.filter(child => moved.has(child));
  parent.children.splice(parent.children.indexOf(group), 1, ...entries);
  return relationships;
}

function drawingSlot(root, parent, shape) {
  if (parent.children.includes(shape)) return { slot: shape, drawings: [shape] };
  const choice = findParent(root, shape);
  const alternate = choice && findParent(root, choice);
  if (alternate?.name.namespaceUri === compatibility && alternate.name.localName === 'AlternateContent' && parent.children.includes(alternate)) {
    const id = attribute(directShapeIdentity(shape), 'id');
    const drawings = elementChildren(alternate).map(branch => {
      const members = elementChildren(branch);
      const alternateShape = members[0];
      return members.length === 1 && alternateShape.name.namespaceUri === shape.name.namespaceUri
        && alternateShape.name.localName === shape.name.localName && attribute(directShapeIdentity(alternateShape), 'id') === id
        ? alternateShape : undefined;
    });
    if (drawings.length && drawings.every(Boolean)) return { slot: alternate, drawings };
  }
  throw new Error('PPTX grouping requires objects from the same drawing parent');
}

function writeEquivalentTransforms(shapes, profile, transform) {
  if (shapes.length > 1) {
    const signature = shape => {
      const p = profile.presentationml, a = profile.drawingml;
      const child = (parent, local, namespace) => firstChildInNamespace(parent, local, namespace);
      const properties = child(shape, shape.name.localName === 'grpSp' ? 'grpSpPr' : 'spPr', p);
      const frame = child(shape, 'xfrm', p) ?? child(properties, 'xfrm', a);
      const point = (kind, keys) => keys.map(key => attribute(child(frame, kind, a), key));
      return JSON.stringify([frame !== undefined, attribute(frame, 'rot'), attribute(frame, 'flipH'), attribute(frame, 'flipV'),
        point('off', ['x', 'y']), point('ext', ['cx', 'cy']), point('chOff', ['x', 'y']), point('chExt', ['cx', 'cy'])]);
    };
    const original = signature(shapes[0]);
    if (shapes.some(shape => signature(shape) !== original)) {
      throw new Error('PPTX alternate drawing placements differ and cannot share an ungrouped transform');
    }
  }
  for (const shape of shapes) writeTransform(shape, profile, transform);
}

function writeTransform(shape, profile, { bounds, rotation, flipHorizontal, flipVertical }) {
  const transform = ensureTransform(shape, profile);
  const position = ensureChild(transform, 'off', 'a', profile.drawingml);
  const sizes = ensureChild(transform, 'ext', 'a', profile.drawingml);
  function set(node, values) {
    for (const [key, value] of Object.entries(values)) setOoxmlAttribute(node, ooxmlName('', key, ''), value);
  }
  set(position, { x: String(bounds.x), y: String(bounds.y) });
  set(sizes, { cx: String(bounds.width), cy: String(bounds.height) });
  set(transform, {
    rot: rotation ? String(Math.round(rotation * 60_000)) : undefined,
    flipH: flipHorizontal ? '1' : undefined,
    flipV: flipVertical ? '1' : undefined,
  });
}
