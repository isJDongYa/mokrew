// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allDescendants, allShapeNodes, attribute, directShapeIdentity, ensureTransform, findParent, firstChild, removeNode,
  requiredShape, slideEditContext,
} from '../presentation/editorXmlSupport.js';

export function writePptxGroupCopy(entries, edit) {
  const context = slideEditContext(entries, edit.slideId);
  const source = requiredShape(context.slideRoot, edit.shapeId);
  const parent = findParent(context.slideRoot, source);
  if (!parent || !['spTree', 'grpSp', 'Choice', 'Fallback'].includes(parent.name.localName)) {
    throw new Error(`PPTX copied group has no native drawing parent: ${edit.shapeId}`);
  }
  const duplicate = cloneOoxmlNode(source);
  const shapeIds = new Map(Object.entries(edit.identities));
  const liveIds = new Set(edit.availableShapeIds);
  const present = new Set();
  for (const element of [duplicate, ...allShapeNodes(duplicate)]) {
    const identity = directShapeIdentity(element);
    if (!identity) continue;
    const sourceId = attribute(identity, 'id');
    if (!sourceId) continue;
    const copyId = shapeIds.get(sourceId);
    if (!copyId) throw new Error(`PPTX copied group has no assigned AST identity for drawing: ${sourceId}`);
    present.add(sourceId);
    setOoxmlAttribute(identity, plain('id'), copyId);
  }
  if (edit.activeShapeIds.some(id => !present.has(id))) {
    throw new Error(`PPTX copied group no longer matches its native drawing subtree: ${edit.shapeId}`);
  }
  for (const endpoint of allDescendants(duplicate).filter(node =>
    node.name.namespaceUri === context.inspection.profile.drawingml && ['stCxn', 'endCxn'].includes(node.name.localName))) {
    const sourceId = attribute(endpoint, 'id');
    const copyId = shapeIds.get(sourceId);
    if (copyId) setOoxmlAttribute(endpoint, plain('id'), copyId);
    else if (!liveIds.has(sourceId)) removeNode(findParent(duplicate, endpoint), endpoint);
  }
  setOoxmlAttribute(directShapeIdentity(duplicate), plain('name'), edit.name);
  if (edit.bounds) {
    const transform = source.name.localName === 'grpSp'
      ? firstChild(firstChild(duplicate, 'grpSpPr'), 'xfrm') : ensureTransform(duplicate, context.inspection.profile);
    const offset = firstChild(transform, 'off'), extent = firstChild(transform, 'ext');
    if (!offset || !extent) throw new Error('PPTX duplicated drawing requires an explicit transform');
    for (const field of ['x','y']) setOoxmlAttribute(offset, plain(field), String(edit.bounds[field]));
    setOoxmlAttribute(extent, plain('cx'), String(edit.bounds.width));
    setOoxmlAttribute(extent, plain('cy'), String(edit.bounds.height));
  }
  parent.children.splice(parent.children.indexOf(source) + 1, 0, duplicate);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

const plain = name => ooxmlName('', name, '');
