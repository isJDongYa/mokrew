// @ts-nocheck
import { changeDiagramHierarchy, readDiagramHierarchy } from '@mokrew/document/drawing/hierarchy-diagram';
import { canInsertProcessNode, insertProcessNode } from '@mokrew/document/drawing/process-diagram';
import { posix as path } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { canSplitPptxDiagram, splitPptxDiagram } from './diagramSplit.js';
import { diagramAppearance, editDiagramAppearance } from './diagramAppearance.js';
import { pptxRelationshipsFor } from './package.js';
import {
  allocatePart, allocateRelationshipId, allDescendants, attribute, elementChildren, elementText, firstChild, firstDescendant, requiredShape,
  relativeTarget, root, setElementText, slideEditContext, textElement,
} from './editorXmlSupport.js';

const drawingNamespace = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const isDiagram = node => /\/drawingml\/(?:2006\/)?diagram$/u.test(node?.name?.namespaceUri ?? '');
const relationshipAttribute = (node, name) => node?.attributes.find(attribute => attribute.name.localName === name
  && /\/relationships$/u.test(attribute.name.namespaceUri))?.value;
const partDefinition = {
  data: ['dm', 'diagramData', 'dataModel'],
  layout: ['lo', 'diagramLayout', 'layoutDef'],
  quickStyle: ['qs', 'diagramQuickStyle', 'styleDef'],
  colors: ['cs', 'diagramColors', 'colorsDef'],
};

function readPart(context, records, id, kind, rootName) {
  const relation = records.get(id);
  if (!relation?.type.endsWith('/' + kind) || relation.targetMode !== 'Internal'
    || !context.entries.has(relation.resolvedTarget)) return undefined;
  const partPath = relation.resolvedTarget;
  const document = parseOoxmlXml(readArchiveText(context.entries, partPath), partPath);
  const element = root(processMarkupCompatibility(document, SUPPORTED_PPTX_NAMESPACES));
  if (element?.name.localName !== rootName || (kind === 'diagramDrawing' ? element.name.namespaceUri !== drawingNamespace : !isDiagram(element))) return undefined;
  return { partPath, relation, document, element };
}

function diagramSource(graphic, context) {
  const related = firstChild(graphic, 'relIds');
  if (!isDiagram(related)) return undefined;
  const parts = Object.fromEntries(Object.entries(partDefinition).map(([slot, [name, kind, rootName]]) => [
    slot, readPart(context, context.relationshipMap, relationshipAttribute(related, name), kind, rootName),
  ]));
  const data = parts.data;
  if (!data) return undefined;
  const extension = allDescendants(firstChild(data.element, 'extLst')).find(item =>
    item.name.localName === 'dataModelExt' && item.name.namespaceUri === drawingNamespace);
  const id = attribute(extension, 'relId');
  const internal = new Map(pptxRelationshipsFor(context.packageModel, data.partPath).map(relation => [relation.id, relation]));
  parts.drawing = readPart(context, context.relationshipMap, id, 'diagramDrawing', 'drawing')
    ?? readPart(context, internal, id, 'diagramDrawing', 'drawing');
  return parts;
}

function diagramText(body) {
  return elementChildren(body, 'p').map(paragraph => elementChildren(paragraph).map(node =>
    node.name.localName === 'br' ? '\n' : ['r', 'fld'].includes(node.name.localName) ? elementText(firstChild(node, 't')) : '').join('')).join('\n');
}
function modelRecords(part) {
  return elementChildren(firstChild(part, 'ptLst'), 'pt').map(point => {
    const properties = firstChild(point, 'prSet');
    return {
      id: attribute(point, 'modelId'), type: attribute(point, 'type') ?? 'node',
      association: attribute(properties, 'presAssocID'), presentationName: attribute(properties, 'presName'),
      text: diagramText(firstChild(point, 't')), point,
    };
  });
}

function cachedShapes(part) {
  return allDescendants(firstChild(part, 'spTree')).filter(node => node.name.namespaceUri === drawingNamespace && node.name.localName === 'sp');
}

function textShapes(records, drawing, id) {
  const ids = new Set([id, ...records.filter(item => item.association === id).map(item => item.id)]);
  return cachedShapes(drawing).filter(shape => ids.has(attribute(shape, 'modelId'))
    && firstChild(shape, 'txBody'));
}

function modelConnections(part) {
  return elementChildren(firstChild(part, 'cxnLst'), 'cxn').map(link => Object.freeze({
    id: attribute(link, 'modelId'), type: attribute(link, 'type') ?? 'parOf',
    sourceId: attribute(link, 'srcId'), destinationId: attribute(link, 'destId'),
    sourceOrder: Number(attribute(link, 'srcOrd') ?? 0), destinationOrder: Number(attribute(link, 'destOrd') ?? 0),
  }));
}

function orderSemanticLabels(nodes, connections) {
  const labels = nodes.filter(node => ['node', 'asst'].includes(node.type));
  const byId = new Map(labels.map(node => [node.id, node]));
  const children = new Map();
  for (const edge of connections) {
    if (edge.type !== 'parOf' || !byId.has(edge.destinationId)) continue;
    const group = children.get(edge.sourceId) ?? [];
    group.push(edge);
    children.set(edge.sourceId, group);
  }
  const seen = new Set();
  const output = [];
  const visit = (id, depth = 0) => {
    if (seen.has(id) || depth > 64) return;
    seen.add(id);
    const node = byId.get(id);
    if (node) output.push(node);
    for (const edge of [...(children.get(id) ?? [])].sort((left, right) => left.sourceOrder - right.sourceOrder)) visit(edge.destinationId, depth + 1);
  };
  for (const root of nodes.filter(node => node.type === 'doc')) visit(root.id);
  for (const label of labels) visit(label.id);
  return output;
}

function layoutTree(node, depth = 0) {
  if (!node || depth > 40) return undefined;
  const algorithms = elementChildren(node, 'alg').map(algorithm => Object.freeze({
    type: attribute(algorithm, 'type'),
    parameters: Object.freeze(elementChildren(algorithm, 'param').map(parameter => Object.freeze({
      type: attribute(parameter, 'type'), value: attribute(parameter, 'val'),
    }))),
  }));
  return Object.freeze({
    kind: node.name.localName, name: attribute(node, 'name'),
    attributes: Object.freeze(Object.fromEntries(node.attributes.filter(item => item.name.namespaceUri === '')
      .map(item => [item.name.localName, item.value]))),
    algorithms: Object.freeze(algorithms),
    children: Object.freeze(elementChildren(node).filter(item => ['layoutNode', 'forEach', 'choose', 'if', 'else'].includes(item.name.localName))
      .map(child => layoutTree(child, depth + 1)).filter(Boolean)),
  });
}

export function parsePptxDiagram(graphic, context, parseDrawing) {
  const parts = diagramSource(graphic, context);
  if (!parts) return undefined;
  const records = modelRecords(parts.data.element);
  const drawing = parts.drawing?.element;
  const tree = firstChild(drawing, 'spTree');
  const relationships = parts.drawing ? pptxRelationshipsFor(context.packageModel, parts.drawing.partPath) : [];
  const shapes = tree ? parseDrawing(tree, new Map(relationships.map(relation => [relation.id, relation]))) : [];
  const group = firstChild(firstChild(tree, 'grpSpPr'), 'xfrm');
  const offset = firstChild(group, 'chOff') ?? firstChild(group, 'off');
  const extent = firstChild(group, 'chExt') ?? firstChild(group, 'ext');
  const x = Number(attribute(offset, 'x')) || 0, y = Number(attribute(offset, 'y')) || 0;
  const width = Number(attribute(extent, 'cx')) || Math.max(1, ...shapes.map(shape => shape.bounds.x + shape.bounds.width - x));
  const height = Number(attribute(extent, 'cy')) || Math.max(1, ...shapes.map(shape => shape.bounds.y + shape.bounds.height - y));
  const layout = parts.layout?.element;
  const editableIds = new Set(cachedShapes(drawing).filter(shape => firstChild(shape, 'txBody'))
    .map(shape => attribute(shape, 'modelId')));
  for (const item of records) if (item.association && editableIds.has(item.id)) editableIds.add(item.association);
  const nodes = records.filter(item => item.id).map(({ point, ...item }) => Object.freeze({
    ...item, editable: ['node', 'asst'].includes(item.type) && !!firstChild(point, 't') && editableIds.has(item.id),
  }));
  const connections = modelConnections(parts.data.element);
  const ordered = orderSemanticLabels(nodes, connections);
  const labels = ordered.map(item => item.text).filter(Boolean);
  const hierarchy = drawing ? readDiagramHierarchy(parts.data.element, drawing, { width, height }) : undefined;
  return Object.freeze({
    parts: Object.freeze(Object.fromEntries(Object.entries(parts).filter(([, part]) => part).map(([slot, part]) => [slot, part.partPath]))),
    nodes: Object.freeze(nodes), connections: Object.freeze(connections),
    semanticOrder: Object.freeze(ordered.map(item => item.id)),
    canInsert: !!drawing && canInsertProcessNode(parts.data.element, drawing),
    canSplit: !!drawing && canSplitPptxDiagram(drawing),
    appearance: diagramAppearance(parts.data.element, drawing, layout, parts.colors?.element, parts.quickStyle?.element),
    ...(hierarchy ? { hierarchy: Object.freeze(hierarchy) } : {}),
    layout: layout && Object.freeze({ name: attribute(firstChild(layout, 'title'), 'val'),
      id: attribute(layout, 'uniqueId'), tree: layoutTree(firstChild(layout, 'layoutNode')) }),
    styleName: attribute(firstChild(parts.quickStyle?.element, 'title'), 'val'),
    colorName: attribute(firstChild(parts.colors?.element, 'title'), 'val'),
    labels: Object.freeze(labels), drawing: Object.freeze(shapes), viewport: Object.freeze({ x, y, width, height }),
  });
}

function replaceText(body, value, profile) {
  const runs = allDescendants(body).filter(node => node.name.namespaceUri === profile.drawingml && node.name.localName === 'r');
  const targets = runs.map(run => firstChild(run, 't')).filter(Boolean);
  if (!targets.length) {
    const paragraph = firstChild(body, 'p');
    if (!paragraph) throw new Error('PPTX diagram text body has no editable paragraph');
    const run = { kind: 'element', name: { prefix: 'a', localName: 'r', namespaceUri: profile.drawingml }, attributes: [],
      children: [textElement(value, profile)] };
    const ending = firstChild(paragraph, 'endParaRPr');
    paragraph.children.splice(ending ? paragraph.children.indexOf(ending) : paragraph.children.length, 0, run);
    return;
  }
  for (const [index, target] of targets.entries()) setElementText(target, index === 0 ? value : '');
}

function preserveDiagramSiblings(context, frame, parts) {
  const packageModel = context.inspection.packageModel;
  const associations = packageModel.relationshipSets.flatMap(set => set.relationships);
  const frameReferences = allDescendants(context.slideRoot).filter(node => isDiagram(node) && node.name.localName === 'relIds'
    && relationshipAttribute(node, 'dm') === parts.data.relation.id);
  const shared = [parts.data, parts.drawing].some(part => associations.filter(relation =>
    relation.targetMode === 'Internal' && relation.resolvedTarget === part.partPath).length > 1);
  if (!shared && frameReferences.length < 2) return [...context.slide.relationships];

  const owner = context.slide.partPath;
  const relations = [...context.slide.relationships];
  const profile = context.inspection.profile;
  const copied = [];
  const overrides = {};
  for (const [slot, suffix] of [['data', 'diagramData'], ['drawing', 'diagramDrawing']]) {
    const source = parts[slot].partPath;
    const destination = allocatePart(context.entries, path.dirname(source), slot, '.xml');
    // Reserve the part while allocating the next path and preserve the original file.
    context.entries.set(destination, context.entries.get(source));
    const nested = pptxRelationshipsFor(packageModel, source).filter(relation =>
      slot !== 'data' || !relation.type.endsWith('/diagramDrawing')).map(relation => relation.targetMode === 'External'
      ? relation : { ...relation, target: relativeTarget(destination, relation.resolvedTarget) });
    if (nested.length) updateOoxmlRelationships(context.entries, destination, { upsert: nested });
    overrides[destination] = ooxmlContentTypeForPart(packageModel.contentTypes, source);
    const id = allocateRelationshipId(relations);
    const relation = { id, type: parts[slot].relation.type || profile.documentRelationships + '/' + suffix,
      target: relativeTarget(owner, destination), targetMode: 'Internal' };
    copied.push(relation);
    relations.push(relation);
    parts[slot].partPath = destination;
    if (slot === 'data') {
      const link = firstDescendant(frame, 'relIds');
      setOoxmlAttribute(link, ooxmlName('r', 'dm', profile.relationshipAttributes), id);
    } else {
      const extension = allDescendants(firstChild(root(parts.data.document), 'extLst')).find(node =>
        node.name.localName === 'dataModelExt' && node.name.namespaceUri === drawingNamespace);
      setOoxmlAttribute(extension, ooxmlName('', 'relId', ''), id);
    }
  }
  updateOoxmlContentTypes(context.entries, { overrides });
  updateOoxmlRelationships(context.entries, owner, { upsert: copied });
  writeArchiveText(context.entries, owner, serializeOoxmlXml(context.slideDocument));
  return relations;
}

function preserveAppearanceSiblings(context, frame, parts, slots, relations) {
  const owner = context.slide.partPath;
  const profile = context.inspection.profile;
  const packageModel = context.inspection.packageModel;
  const associations = packageModel.relationshipSets.flatMap(set => set.relationships);
  const links = allDescendants(context.slideRoot).filter(node => isDiagram(node) && node.name.localName === 'relIds');
  const selected = firstDescendant(frame, 'relIds');
  const copied = [];
  const overrides = {};
  for (const slot of slots.filter(slot => slot !== 'data' && slot !== 'drawing')) {
    const part = parts[slot];
    const [key] = partDefinition[slot];
    const shared = associations.filter(relation => relation.targetMode === 'Internal' && relation.resolvedTarget === part.partPath).length > 1
      || links.filter(link => relationshipAttribute(link, key) === part.relation.id).length > 1;
    if (!shared) continue;
    const source = part.partPath;
    const target = allocatePart(context.entries, path.dirname(source), slot, '.xml');
    const id = allocateRelationshipId(relations);
    const relation = { id, type: part.relation.type, target: relativeTarget(owner, target), targetMode: 'Internal' };
    context.entries.set(target, context.entries.get(source));
    const dependencies = pptxRelationshipsFor(packageModel, source).map(dependency => dependency.targetMode === 'External'
      ? dependency : { ...dependency, target: relativeTarget(target, dependency.resolvedTarget) });
    if (dependencies.length) updateOoxmlRelationships(context.entries, target, { upsert: dependencies });
    overrides[target] = ooxmlContentTypeForPart(packageModel.contentTypes, source);
    copied.push(relation);
    relations.push(relation);
    part.partPath = target;
    setOoxmlAttribute(selected, ooxmlName('r', key, profile.relationshipAttributes), id);
  }
  if (!copied.length) return;
  updateOoxmlContentTypes(context.entries, { overrides });
  updateOoxmlRelationships(context.entries, owner, { upsert: copied });
  writeArchiveText(context.entries, owner, serializeOoxmlXml(context.slideDocument));
}

function diagramViewport(ast, command) {
  const slide = ast.presentation.slides.find(item => item.id === command.slideId);
  const all = shapes => shapes.flatMap(shape => [shape, ...all(shape.children ?? [])]);
  return all(slide?.elements ?? []).find(shape => shape.id === command.shapeId)?.diagram?.viewport;
}

export function editPptxDiagram(entries, ast, command) {
  const context = slideEditContext(entries, command.slideId);
  const frame = requiredShape(context.slideRoot, command.shapeId);
  if (frame.name.localName !== 'graphicFrame') throw new Error('Selected object is not a native PPTX diagram');
  const parts = diagramSource(firstDescendant(frame, 'graphicData'), {
    ...context, packageModel: context.inspection.packageModel,
    relationshipMap: new Map(context.slide.relationships.map(relation => [relation.id, relation])),
  });
  if (!parts?.data || !parts.drawing) throw new Error('Native diagram source or drawing is unavailable');
  const model = root(parts.data.document);
  const layout = root(parts.drawing.document);
  if (command.kind === 'presentation.splitDiagramShapes') {
    splitPptxDiagram(context, frame, parts.drawing, diagramViewport(ast, command));
    return true;
  }
  if (['presentation.setDiagramLayout', 'presentation.setDiagramPalette', 'presentation.resetDiagramStyle'].includes(command.kind)) {
    const documents = Object.fromEntries(Object.entries(parts).filter(([, part]) => part)
      .map(([slot, part]) => [slot, root(part.document)]));
    const changed = editDiagramAppearance(documents, diagramViewport(ast, command), context.inspection.profile, command);
    if (!changed.length) return false;
    const current = preserveDiagramSiblings(context, frame, parts);
    preserveAppearanceSiblings(context, frame, parts, changed, current);
    // Shared data and cache are cloned together to keep the original diagram intact.
    for (const part of new Set(changed.map(slot => parts[slot]).concat([parts.data, parts.drawing]))) {
      writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
    }
    return true;
  }
  if (command.kind === 'presentation.insertDiagramNode' || command.kind === 'presentation.changeDiagramNodeLevel') {
    preserveDiagramSiblings(context, frame, parts);
    if (command.kind === 'presentation.insertDiagramNode') {
      if (!['before', 'after'].includes(command.position)) throw new TypeError('Select a valid SmartArt insertion position');
      insertProcessNode(model, layout, command.text, { id: command.nodeId, before: command.position === 'before' });
    } else {
      const viewport = diagramViewport(ast, command);
      changeDiagramHierarchy(model, layout, viewport ?? {}, { nodeId: command.nodeId, direction: command.direction });
    }
    for (const part of [parts.data, parts.drawing]) writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
    return true;
  }
  const records = modelRecords(model);
  const selected = records.find(item => item.id === command.nodeId && ['node', 'asst'].includes(item.type));
  if (!selected) throw new Error('PPTX diagram semantic node does not exist');
  const body = firstChild(selected.point, 't');
  const linked = textShapes(records, layout, selected.id);
  if (!body || !linked.length) throw new Error('PPTX diagram node has no matching editable drawing text');
  const value = command.text;
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || /[\x00-\x1f]/u.test(value)) {
    throw new TypeError('PPTX diagram text must contain 1–4096 printable characters');
  }
  if (selected.text === value && linked.every(shape => diagramText(firstChild(shape, 'txBody')) === value)) return false;
  preserveDiagramSiblings(context, frame, parts);
  replaceText(body, value, context.inspection.profile);
  for (const shape of linked) replaceText(firstChild(shape, 'txBody'), value, context.inspection.profile);
  for (const part of [parts.data, parts.drawing]) writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
  return true;
}
