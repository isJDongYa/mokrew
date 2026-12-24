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
import type { PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlXmlAttribute, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  attribute, directShapeIdentity, elementChildren, ensureChild, ensureTransform, findParent,
  firstChildInNamespace, requiredShape, slideEditContext, transformElement,
} from '../presentation/editorXmlSupport.js';
import { relationshipReferences } from '../presentation/editorSlideLifecycle.js';

type GroupEdit = Extract<import('../presentationTypes.js').ShapeStructureEdit, { kind: 'groupDrawing' | 'ungroupDrawing' }>;
type Frame = import('@mokrew/pptx-shared/drawing-frame').DrawingTransform;

const compatibility = OOXML_NAMESPACE.markupCompatibility;
const xmlns = (prefix: string, uri: string) => ({ name: ooxmlName('xmlns', prefix, OOXML_NAMESPACE.xmlns), value: uri });
const attr = (name: string, value: unknown) => ({ name: ooxmlName('', name, ''), value: String(value) });

/** Compile a semantic reparenting event without replacing the moved drawing markup. */
export function writePptxDrawingGroup(entries: Map<string, Uint8Array>, edit: GroupEdit) {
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

function group(root: OoxmlXmlElement, parent: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, { shapeId, name, bounds, memberIds, transforms }: Extract<GroupEdit, { kind: 'groupDrawing' }>) {
  const selected = new Map(memberIds.map((id: string) => {
    const shape = requiredShape(root, id);
    return [id, drawingSlot(root, parent, shape)];
  }));
  for (const transform of transforms) {
    const member = selected.get(transform.shapeId);
    if (!member) throw new Error('Missing PPTX group member: ' + transform.shapeId);
    writeEquivalentTransforms(member.drawings, profile, transform);
  }
  const take = new Set<OoxmlXmlNode>([...selected.values()].map(item => item.slot));
  const members = parent.children.filter((child): child is OoxmlXmlElement => child.kind === 'element' && take.has(child));
  if (members.length !== memberIds.length) throw new Error('PPTX drawing group members no longer share the recorded parent');
  const native = nativeGroup(profile, { id: shapeId, name, bounds, childBounds: bounds }, members);
  const last = members.at(-1);
  parent.children = parent.children.flatMap(child => child === last ? [native] : take.has(child) ? [] : [child]);
  return [];
}

function nativeGroup(profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, { id, name, bounds, childBounds, rotation, flipHorizontal, flipVertical }: import('../presentationTypes.js').GroupFrame, members: OoxmlXmlElement[]) {
  const p = profile.presentationml, a = profile.drawingml;
  const presentation = (key: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('p', key, p), attributes, children);
  const drawing = (key: string, attributes: OoxmlXmlAttribute[]) => ooxmlElement(ooxmlName('a', key, a), attributes);
  const transform = transformElement(bounds, profile);
  if (rotation) setOoxmlAttribute(transform, ooxmlName('', 'rot', ''), String(Math.round(rotation * 60_000)));
  if (flipHorizontal) setOoxmlAttribute(transform, ooxmlName('', 'flipH', ''), '1');
  if (flipVertical) setOoxmlAttribute(transform, ooxmlName('', 'flipV', ''), '1');
  transform.children.push(drawing('chOff', [attr('x', childBounds.x), attr('y', childBounds.y)]),
    drawing('chExt', [attr('cx', childBounds.width), attr('cy', childBounds.height)]));
  return presentation('grpSp', [xmlns('p', p), xmlns('a', a)], [
    presentation('nvGrpSpPr', [], [
      presentation('cNvPr', [attr('id', id), attr('name', name)]),
      presentation('cNvGrpSpPr'), presentation('nvPr'),
    ]),
    presentation('grpSpPr', [], [transform]),
    ...members,
  ]);
}

function ungroup(root: OoxmlXmlElement, parent: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, { shapeId, transforms, wrappers = [] }: Extract<GroupEdit, { kind: 'ungroupDrawing' }>) {
  const group = requiredShape(root, shapeId);
  if (group.name.localName !== 'grpSp' || !parent.children.includes(group)) {
    throw new Error('PPTX group structure has no direct authored drawing parent');
  }
  assertUngroupableProperties(group, profile);
  const moved = new Map<OoxmlXmlNode, OoxmlXmlElement>();
  const relationships = relationshipReferences(group);
  const declarations = group.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns);
  for (const transform of transforms) {
    const { slot, drawings } = drawingSlot(root, group, requiredShape(root, transform.shapeId));
    writeEquivalentTransforms(drawings, profile, transform);
    for (const { name, value } of declarations) {
      if (!slot.attributes.some((attribute: OoxmlXmlAttribute) => attribute.name.qualifiedName === name.qualifiedName)) setOoxmlAttribute(slot, name, value);
    }
    moved.set(slot, slot);
  }
  for (const wrapper of wrappers) {
    const { slot } = drawingSlot(root, group, requiredShape(root, wrapper.memberId));
    const replacement = nativeGroup(profile, wrapper, [slot]);
    for (const { name, value } of declarations) {
      if (!replacement.attributes.some(attribute => attribute.name.qualifiedName === name.qualifiedName)) setOoxmlAttribute(replacement, name, value);
    }
    moved.set(slot, replacement);
  }
  const groupProperties = new Set(['nvGrpSpPr', 'grpSpPr', 'extLst']);
  if (elementChildren(group).some(child => !moved.has(child)
      && (child.name.namespaceUri !== profile.presentationml || !groupProperties.has(child.name.localName)))) {
    throw new Error('PPTX group has an unsupported authored drawing that cannot be removed safely');
  }
  const entries = group.children.map(child => moved.get(child)).filter(node => node !== undefined);
  if (entries.length !== transforms.length + wrappers.length) throw new Error('PPTX group members no longer match the AST');
  parent.children.splice(parent.children.indexOf(group), 1, ...entries);
  return relationships;
}

function assertUngroupableProperties(group: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const child = (node: OoxmlXmlElement | undefined, name: string) => firstChildInNamespace(node, name, profile.presentationml);
  const properties = child(group, 'grpSpPr');
  const nonVisual = child(group, 'nvGrpSpPr');
  const extraProperties = elementChildren(properties).some(node => node.name.localName !== 'xfrm'
    || node.name.namespaceUri !== profile.drawingml);
  const actions = elementChildren(child(nonVisual, 'cNvPr')).length || elementChildren(child(nonVisual, 'nvPr')).length;
  if (extraProperties || actions || child(group, 'extLst') || group.attributes.some(({ name }) => name.namespaceUri === compatibility)) {
    throw new Error('PPTX group cannot be ungrouped while it has collective styling, actions, or extensions');
  }
}

function drawingSlot(root: OoxmlXmlElement, parent: OoxmlXmlElement, shape: OoxmlXmlElement) {
  if (parent.children.includes(shape)) return { slot: shape, drawings: [shape] };
  const choice = findParent(root, shape);
  const alternate = choice && findParent(root, choice);
  if (alternate?.name.namespaceUri === compatibility && alternate.name.localName === 'AlternateContent' && parent.children.includes(alternate)) {
    const id = attribute(directShapeIdentity(shape), 'id');
    const drawings = elementChildren(alternate).map(branch => {
      const members = elementChildren(branch);
      const alternateShape = itemAt(members, 0);
      return members.length === 1 && alternateShape.name.namespaceUri === shape.name.namespaceUri
        && alternateShape.name.localName === shape.name.localName && attribute(directShapeIdentity(alternateShape), 'id') === id
        ? alternateShape : undefined;
    });
    if (drawings.length && drawings.every(entry => entry !== undefined)) return { slot: alternate, drawings };
  }
  throw new Error('PPTX grouping requires objects from the same drawing parent');
}

function writeEquivalentTransforms(shapes: readonly OoxmlXmlElement[], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, transform: Frame) {
  if (shapes.length > 1 && shapes[0]) {
    const signature = (shape: OoxmlXmlElement) => {
      const p = profile.presentationml, a = profile.drawingml;
      const child = (parent: OoxmlXmlElement | undefined, local: string, namespace: string) => firstChildInNamespace(parent, local, namespace);
      const properties = child(shape, shape.name.localName === 'grpSp' ? 'grpSpPr' : 'spPr', p);
      const frame = child(shape, 'xfrm', p) ?? child(properties, 'xfrm', a);
      const point = (kind: string, keys: string[]) => keys.map(key => attribute(child(frame, kind, a), key));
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

function writeTransform(shape: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, { bounds, rotation, flipHorizontal, flipVertical }: Frame) {
  const transform = ensureTransform(shape, profile);
  const position = ensureChild(transform, 'off', 'a', profile.drawingml);
  const sizes = ensureChild(transform, 'ext', 'a', profile.drawingml);
  function set(node: OoxmlXmlElement, values: Record<string, string | undefined>) {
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
