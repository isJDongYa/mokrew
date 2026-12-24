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
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { getOoxmlAttribute, ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import type { DrawingGeometrySource, DrawingPathCommand } from '@mokrew/document/drawing/shape-geometry-core';
import { elementChildrenInNamespace, firstChildInNamespace, insertBeforeNamedChildren, requiredShape, slideEditContext } from '../presentation/editorXmlSupport.js';

type Syntax = ReturnType<typeof requiredShape>;

const attribute = (name: string) => ooxmlName('', name, '');

export function writePptxShapeGeometry(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, geometry: DrawingGeometrySource,
  guidesChanged: boolean, pointsChanged: boolean, replacePreset = false): void {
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
  if (replacePreset && geometry.kind === 'preset' && geometry.preset) {
    const active = firstChildInNamespace(properties, 'prstGeom', drawingml) ?? firstChildInNamespace(properties, 'custGeom', drawingml);
    const authored = active && raw.get(active);
    if (!authored) throw new Error('PPTX shape geometry is absent from the source slide: ' + shapeId);
    const name = (local: string) => ooxmlName(authored.name.prefix, local, drawingml);
    authored.name = name('prstGeom');
    setOoxmlAttribute(authored, attribute('prst'), geometry.preset);
    const guides: Syntax = ooxmlElement(name('avLst'));
    for (const guide of geometry.adjustments) {
      const entry = ooxmlElement(name('gd'));
      setOoxmlAttribute(entry, attribute('name'), guide.name);
      setOoxmlAttribute(entry, attribute('fmla'), guide.formula);
      guides.children.push(entry);
    }
    authored.children = [guides];
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  const container = firstChildInNamespace(properties, geometry.kind === 'custom' ? 'custGeom' : 'prstGeom', drawingml);
  if (!container) throw new Error('PPTX shape geometry is absent from the source slide: ' + shapeId);
  if (guidesChanged) writeGuides(raw, container, drawingml, geometry);
  if (pointsChanged) writePoints(raw, container, drawingml, geometry);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function authoredGeometry(raw: WeakMap<Syntax, Syntax>, node: Syntax) {
  const source = raw.get(node);
  if (!source) throw new Error('PPTX geometry has no matching source in the original shape');
  return source;
}

function writeGuides(raw: WeakMap<Syntax, Syntax>, container: Syntax, namespace: string, geometry: DrawingGeometrySource) {
  const authored = authoredGeometry(raw, container);
  const name = (local: string) => ooxmlName(authored.name.prefix, local, namespace);
  const active = firstChildInNamespace(container, 'avLst', namespace);
  const native = active ? authoredGeometry(raw, active) : ooxmlElement(name('avLst'));
  if (!active) insertBeforeNamedChildren(authored, native, ['gdLst', 'ahLst', 'cxnLst', 'rect', 'pathLst']);
  const existing = elementChildrenInNamespace(active, 'gd', namespace);
  for (const guide of geometry.adjustments) {
    const index = existing.findIndex((element: Syntax) => getOoxmlAttribute(element, '', 'name') === guide.name);
    const [matched] = index >= 0 ? existing.splice(index, 1) : [];
    if (matched) setOoxmlAttribute(authoredGeometry(raw, matched), attribute('fmla'), guide.formula);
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
    const owner = paths[pathIndex];
    if (!owner) throw new Error('The authored PPTX path is unavailable');
    const steps = elementChildrenInNamespace(owner, undefined, namespace);
    if (steps.length !== path.commands.length || path.commands.some((step, index) => step.kind !== steps[index]?.name.localName)) {
      writePathStructure(raw, owner, namespace, steps, path.commands);
      continue;
    }
    for (const [stepIndex, step] of path.commands.entries()) {
      const active = steps[stepIndex];
      if (active?.name.localName !== step.kind) throw new Error('PPTX geometry command no longer matches the authored path');
      const points = elementChildrenInNamespace(active, 'pt', namespace);
      for (const [index, value] of step.points.entries()) {
        const point = points[index];
        if (!point) throw new Error('PPTX geometry point no longer matches the authored path');
        for (const axis of ['x', 'y'] as const) {
          const authored = getOoxmlAttribute(point, '', axis);
          if (value[axis] !== (authored ?? '')) setOoxmlAttribute(authoredGeometry(raw, point), attribute(axis), value[axis]);
        }
      }
    }
  }
}

function writePathStructure(raw: WeakMap<Syntax, Syntax>, owner: Syntax, namespace: string, original: Syntax[],
  updated: readonly DrawingPathCommand[]) {
  const same = (element: Syntax | undefined, command: DrawingPathCommand | undefined) => {
    if (!element || !command || element.name.localName !== command.kind) return false;
    const points: Syntax[] = elementChildrenInNamespace(element, 'pt', namespace);
    return points.length === command.points.length && points.every((point, index) =>
      (['x', 'y'] as const).every(axis => getOoxmlAttribute(point, '', axis) === itemAt(command.points, index)[axis]))
      && (!command.arc || Object.entries(command.arc).every(([key, value]) => getOoxmlAttribute(element, '', key) === value));
  };
  let before = 0;
  let after = 0;
  const common = Math.min(original.length, updated.length);
  while (before < common && same(original[before], updated[before])) before++;
  while (before + after < common && same(original.at(-after - 1), updated.at(-after - 1))) after++;
  const authored = authoredGeometry(raw, owner);
  const removed = new Set(original.slice(before, original.length - after).map(node => authoredGeometry(raw, node)));
  const afterFirst = original[original.length - after];
  const anchor = removed.values().next().value ?? (afterFirst && authoredGeometry(raw, afterFirst));
  const at = anchor ? authored.children.indexOf(anchor) : authored.children.length;
  if (at < 0 || [...removed].some(child => !authored.children.includes(child)))
    throw new Error('This path has an alternate native representation that cannot be restructured');
  const name = (part: string) => ooxmlName(authored.name.prefix, part, namespace);
  const replacement = updated.slice(before, updated.length - after).map(step => {
    const command: Syntax = ooxmlElement(name(step.kind));
    for (const [key, value] of Object.entries(step.arc ?? {})) setOoxmlAttribute(command, attribute(key), value);
    for (const point of step.points) {
      const node = ooxmlElement(name('pt'));
      for (const axis of ['x', 'y'] as const) setOoxmlAttribute(node, attribute(axis), point[axis]);
      command.children.push(node);
    }
    return command;
  });
  authored.children.splice(at, 0, ...replacement);
  authored.children = authored.children.filter(child => child.kind !== 'element' || !removed.has(child));
}
