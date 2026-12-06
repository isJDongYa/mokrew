// @ts-nocheck
import { cloneOoxmlNode, ooxmlElement, ooxmlName } from '@mokrew/document/opc/ooxml/xmlAst';
import { allocateRelationshipId, allDescendants, attribute, elementChildren, elementText, firstChild, firstDescendant,
  referencedPptxRelationshipIds, relativeTarget, transformElement } from './editorXmlSupport.js';

const cacheNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const cacheTypes = new Set(['sp', 'grpSp', 'pic', 'cxnSp']);
const drawable = item => item.name.namespaceUri === cacheNamespace && cacheTypes.has(item.name.localName);
const cacheMembers = tree => elementChildren(tree).filter(drawable);

export function canSplitPptxDiagram(cache) {
  const safeTree = tree => elementChildren(tree).every(item => drawable(item)
    || ['nvGrpSpPr', 'grpSpPr', 'extLst'].includes(item.name.localName));
  const valid = node => {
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

export function makePptxDiagramSplitGroup(cache, shape, viewport, profile, next) {
  if (!canSplitPptxDiagram(cache) || !viewport || !(viewport.width > 0 && viewport.height > 0)) {
    throw new Error('PPTX diagram drawing has no compatible shapes to split');
  }
  const p = (name, attributes = [], children = []) => ooxmlElement(ooxmlName('p', name, profile.presentationml), attributes, children);
  const a = (name, attributes = [], children = []) => ooxmlElement(ooxmlName('a', name, profile.drawingml), attributes, children);
  const plain = (name, value) => ({ name: ooxmlName('', name, ''), value: String(value) });
  const retype = (node, name, prefix = 'p') => {
    const clone = cloneOoxmlNode(node);
    clone.name = ooxmlName(prefix, name, prefix === 'p' ? profile.presentationml : profile.drawingml);
    return clone;
  };
  const caption = (node, kind) => elementText(firstDescendant(firstChild(node, 'txBody'), 't')).trim()
    || attribute(firstDescendant(node, 'cNvPr'), 'name') || kind;
  const each = nodes => nodes.filter(Boolean);
  const nonVisual = (container, detail, identity, name, textBox = false) => p(container, [], [
    p('cNvPr', [plain('id', identity), plain('name', name)]),
    p(detail, textBox ? [plain('txBox', '1')] : []), p('nvPr'),
  ]);
  function convert(item) {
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

export function rebasePptxDiagramSplitRelationships(group, available, ownerRelationships, ownerPart) {
  const current = [...ownerRelationships];
  const map = new Map();
  const added = [];
  const dependencies = new Map();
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
      if (property.name.namespaceUri.endsWith('/relationships') && map.has(property.value)) property.value = map.get(property.value);
    }
  }
  return { added, dependencies: [...dependencies.values()] };
}
