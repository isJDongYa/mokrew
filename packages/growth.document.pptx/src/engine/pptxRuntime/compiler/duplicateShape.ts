// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { allocatePptxNativeId, PPTX_MAX_SHAPE_ID } from '../ast/nodeIdentity.js';
import {
  allDescendants, allShapeNodes, attribute, directShapeIdentity, findParent, firstChild, removeNode,
  requiredShape, slideEditContext,
} from '../presentation/editorXmlSupport.js';

export function writePptxGroupCopy(entries, edit) {
  const context = slideEditContext(entries, edit.slideId);
  const source = requiredShape(context.slideRoot, edit.shapeId);
  const parent = findParent(context.slideRoot, source);
  if (source.name.localName !== 'grpSp' || !parent || !['spTree', 'grpSp', 'Choice', 'Fallback'].includes(parent.name.localName)) {
    throw new Error(`PPTX copied group has no native drawing parent: ${edit.shapeId}`);
  }
  const duplicate = cloneOoxmlNode(source);
  const shapeIds = new Map(Object.entries(edit.identities));
  const liveIds = new Set(edit.availableShapeIds);
  const reserved = new Set([...edit.reservedShapeIds, ...allShapeNodes(context.slideRoot).map(node => attribute(directShapeIdentity(node), 'id'))]);
  const present = new Set();
  for (const element of [duplicate, ...allShapeNodes(duplicate)]) {
    const identity = directShapeIdentity(element);
    if (!identity) continue;
    const sourceId = attribute(identity, 'id');
    if (!sourceId) continue;
    const copyId = shapeIds.get(sourceId) ?? allocatePptxNativeId(reserved, 1, PPTX_MAX_SHAPE_ID);
    reserved.add(copyId);
    present.add(sourceId);
    shapeIds.set(sourceId, copyId);
    setOoxmlAttribute(identity, plain('id'), copyId);
  }
  if (Object.keys(edit.identities).some(id => !present.has(id))) {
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
  if (edit.offsetX || edit.offsetY) {
    const offset = firstChild(firstChild(firstChild(duplicate, 'grpSpPr'), 'xfrm'), 'off');
    if (!offset) throw new Error('PPTX duplicated group requires an explicit transform');
    setOoxmlAttribute(offset, plain('x'), String(Number(attribute(offset, 'x') ?? 0) + edit.offsetX));
    setOoxmlAttribute(offset, plain('y'), String(Number(attribute(offset, 'y') ?? 0) + edit.offsetY));
  }
  parent.children.splice(parent.children.indexOf(source) + 1, 0, duplicate);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

const plain = name => ooxmlName('', name, '');
