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
import type { PresentationDrawing, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlPackageRelationship, OoxmlXmlAttribute, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { allocateRelationshipId, allDescendants, attribute, elementChildren, elementText, firstChild, firstDescendant,
  paragraphElement, referencedPptxRelationshipIds, relativeTarget, transformElement } from './editorXmlSupport.js';

const cacheNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const cacheTypes = new Set(['sp', 'grpSp', 'pic', 'cxnSp']);
const drawable = (item: OoxmlXmlElement) => item.name.namespaceUri === cacheNamespace && cacheTypes.has(item.name.localName);
const cacheMembers = (tree: OoxmlXmlElement | undefined) => elementChildren(tree).filter(drawable);

export function canSplitPptxDiagram(cache: OoxmlXmlElement) {
  const safeTree = (tree: OoxmlXmlElement | undefined) => elementChildren(tree).every(item => drawable(item)
    || ['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(item.name.localName));
  const valid = (node: OoxmlXmlElement) => {
    const kind = node.name.localName;
    const container = firstChild(node, kind === 'grpSp' ? 'grpSpPr' : 'spPr');
    const transform = firstChild(container, 'xfrm');
    return !!(firstChild(transform, 'off') && firstChild(transform, 'ext'))
      && (kind !== 'grpSp' || (safeTree(node) && cacheMembers(node).every(valid)));
  };
  const tree = firstChild(cache, 'spTree');
  const members = cacheMembers(tree);
  return members.length > 0 && safeTree(tree) && members.every(valid);
}

export function makePptxDiagramTextBox(shape: PresentationDrawing, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  if (!shape.diagram) throw new Error('Missing SmartArt model');
  const { nodes, connections, semanticOrder, readOnlyReason } = shape.diagram;
  if (readOnlyReason || !semanticOrder.length) throw new Error('The selected SmartArt has no editable outline');
  const byId = new Map(nodes.map(item => [item.id,item]));
  const parent = new Map<string | undefined,string | undefined>();
  for (const edge of connections) if (edge.type === 'parOf') {
    if (parent.has(edge.destinationId)) throw new Error('SmartArt outline contains ambiguous parents');
    parent.set(edge.destinationId,edge.sourceId);
  }
  const levels = new Map<string | undefined,number>();
  const fontSize = Math.max(8, Math.min(18, Math.floor(shape.bounds.height/12700/(semanticOrder.length*1.5))));
  const paragraphs = semanticOrder.map(id => {
    const node = byId.get(id);
    if (!node) throw new Error('Missing SmartArt node');
    const parentId = parent.get(id);
    const above = parentId === undefined ? undefined : byId.get(parentId);
    if (above && above.type !== 'doc' && !levels.has(above.id)) throw new Error('SmartArt outline has a cycle or missing parent');
    const level = above ? (levels.get(above.id) ?? -1) + 1 : 0;
    if (level > 8) throw new Error('The SmartArt outline exceeds the supported indentation depth');
    levels.set(id,level);
    const runs = node.text.split('\n').flatMap((text: string,i: number) => [...(i ? [{ break:true, text:'\n' }] : []), {text,fontSize}]);
    return paragraphElement({ level, marginLeft:18*level, alignment:'left', runs }, profile);
  });
  const p = (name: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('p', name, profile.presentationml),attrs,children);
  const a = (name: string, attrs: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml),attrs,children);
  const attr = (name: string,value: number | string) => ({name:ooxmlName('',name,''),value:String(value)});
  const transform = transformElement(shape.bounds,profile);
  if (shape.rotation) transform.attributes.push(attr('rot',Math.round(shape.rotation * 60_000)));
  if (shape.flipHorizontal) transform.attributes.push(attr('flipH',1));
  if (shape.flipVertical) transform.attributes.push(attr('flipV',1));
  return p('sp',[],[
    p('nvSpPr',[],[p('cNvPr',[attr('id',shape.id),attr('name',shape.name ?? 'SmartArt')]),p('cNvSpPr',[attr('txBox',1)]),p('nvPr')]),
    p('spPr',[],[transform,a('prstGeom',[attr('prst','rect')],[a('avLst')]),a('noFill'),a('ln',[],[a('noFill')])]),
    p('txBody',[],[a('bodyPr',[attr('anchor','t'),attr('wrap','square')],[a('normAutofit')]),a('lstStyle'),...paragraphs]),
  ]);
}

export function makePptxDiagramSplitGroup(cache: OoxmlXmlElement, shape: PresentationDrawing, viewport: NonNullable<PresentationDrawing['diagram']>['viewport'], profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, next: () => string) {
  if (!canSplitPptxDiagram(cache) || !viewport || !(viewport.width > 0 && viewport.height > 0)) {
    throw new Error('PPTX diagram drawing has no compatible shapes to split');
  }
  const p = (name: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('p', name, profile.presentationml), attributes, children);
  const a = (name: string, attributes: OoxmlXmlAttribute[] = [], children: OoxmlXmlElement[] = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), attributes, children);
  const plain = (name: string, value: string | number) => ({ name: ooxmlName('', name, ''), value: String(value) });
  const retype = (node: OoxmlXmlElement | undefined, name: string, prefix = 'p') => {
    if (!node) throw new Error('Missing diagram shape properties');
    const clone = cloneOoxmlNode(node);
    clone.name = ooxmlName(prefix, name, prefix === 'p' ? profile.presentationml : profile.drawingml);
    return clone;
  };
  const caption = (node: OoxmlXmlElement, kind: string) => elementText(firstDescendant(firstChild(node, 'txBody'), 't')).trim()
    || attribute(firstDescendant(node, 'cNvPr'), 'name') || kind;
  const each = (nodes: (OoxmlXmlElement | undefined | false)[]) => nodes.filter(item => item !== undefined && item !== false);
  const nonVisual = (container: string, detail: string, identity: string, name: string, textBox = false) => p(container, [], [
    p('cNvPr', [plain('id', identity), plain('name', name)]),
    p(detail, textBox ? [plain('txBox', '1')] : []), p('nvPr'),
  ]);
  function convert(item: OoxmlXmlElement): OoxmlXmlElement[] {
    const kind = item.name.localName;
    const title = caption(item, kind === 'grpSp' ? 'SmartArt group' : 'SmartArt shape');
    const transform = firstChild(item, 'txXfrm');
    const text = firstChild(item, 'txBody');
    const box = firstChild(item, 'spPr');
    const style = firstChild(item, 'style');
    if (kind === 'grpSp') {
      return [p('grpSp', [], [nonVisual('nvGrpSpPr', 'cNvGrpSpPr', next(), title),
        retype(firstChild(item, 'grpSpPr'), 'grpSpPr'), ...cacheMembers(item).flatMap(convert)])];
    }
    if (kind === 'pic') {
      const image = firstChild(item, 'blipFill');
      if (!image) throw new Error('PPTX diagram picture has no native blip fill');
      return [p('pic', [], each([nonVisual('nvPicPr', 'cNvPicPr', next(), title),
        retype(image, 'blipFill'), retype(box, 'spPr'), style && retype(style, 'style')]))];
    }
    if (kind === 'cxnSp') {
      return [p('cxnSp', [], each([nonVisual('nvCxnSpPr', 'cNvCxnSpPr', next(), title), retype(box, 'spPr'), style && retype(style, 'style')]))];
    }
    const shape = p('sp', [], each([nonVisual('nvSpPr', 'cNvSpPr', next(), title), retype(box, 'spPr'),
      style && retype(style, 'style'), text && !transform && retype(text, 'txBody')]));
    if (!text || !transform) return [shape];
    // The cached label may be offset independently from its underlying card.
    const textShape = p('sp', [], each([nonVisual('nvSpPr', 'cNvSpPr', next(), title, true),
      p('spPr', [], [retype(transform, 'xfrm', 'a'), a('prstGeom', [plain('prst', 'rect')], [a('avLst')]),
        a('noFill'), a('ln', [], [a('noFill')])]),
      style && retype(style, 'style'), retype(text, 'txBody')]));
    return [shape, textShape];
  }

  const frameTransform = transformElement(shape.bounds, profile, 'p', profile.presentationml);
  if (shape.rotation) frameTransform.attributes.push(plain('rot', Math.round(shape.rotation * 60_000)));
  if (shape.flipHorizontal) frameTransform.attributes.push(plain('flipH', 1));
  if (shape.flipVertical) frameTransform.attributes.push(plain('flipV', 1));
  const off = firstChild(frameTransform, 'off'), ext = firstChild(frameTransform, 'ext');
  if (!off || !ext) throw new Error('PPTX diagram has no native frame position');
  const coordinates = [plain('x', viewport.x), plain('y', viewport.y)];
  const dimensions = [plain('cx', viewport.width), plain('cy', viewport.height)];
  const transform = a('xfrm', cloneOoxmlNode(frameTransform).attributes, [
    retype(off, 'off', 'a'), retype(ext, 'ext', 'a'), a('chOff', coordinates), a('chExt', dimensions),
  ]);
  const id = p('cNvPr', [plain('id', shape.id), plain('name', shape.name ?? 'SmartArt')]);
  const group = p('grpSp', [], [
    p('nvGrpSpPr', [], [id, p('cNvGrpSpPr'), p('nvPr')]),
    p('grpSpPr', [], [transform]), ...cacheMembers(firstChild(cache, 'spTree')).flatMap(convert),
  ]);
  return group;
}

export function rebasePptxDiagramSplitRelationships(group: OoxmlXmlElement, available: readonly OoxmlPackageRelationship[], ownerRelationships: readonly OoxmlPackageRelationship[], ownerPart: string) {
  const current = [...ownerRelationships];
  const map = new Map<string, string>();
  const added: { id: string; target: string; type: string; targetMode: "Internal" | "External"; resolvedTarget: string; diagnostic?: string }[] = [];
  const dependencies = new Map<string, OoxmlPackageRelationship>();
  for (const key of referencedPptxRelationshipIds(group)) {
    const source = available.find(relation => relation.id === key);
    if (!source) {
      const original = current.find(relation => relation.id === key);
      if (original) { dependencies.set(original.id, original); continue; }
      throw new Error('PPTX split diagram has a missing drawing relationship ' + key);
    }
    const existing = current.find(relation => relation.type === source.type && relation.targetMode === source.targetMode
      && (source.targetMode === 'Internal' ? relation.resolvedTarget === source.resolvedTarget : relation.target === source.target));
    if (existing) { map.set(key, existing.id); dependencies.set(existing.id, existing); continue; }
    const id = allocateRelationshipId(current);
    const target = source.targetMode === 'External' ? source.target : relativeTarget(ownerPart, source.resolvedTarget);
    const copied = { ...source, id, target };
    current.push(copied);
    added.push(copied);
    dependencies.set(id, copied);
    map.set(key, id);
  }
  for (const node of allDescendants(group)) {
    for (const property of node.attributes ?? []) {
      if (property.name.namespaceUri.endsWith('/relationships') && map.has(property.value)) property.value = map.get(property.value) ?? property.value;
    }
  }
  return { added, dependencies: [...dependencies.values()] };
}
