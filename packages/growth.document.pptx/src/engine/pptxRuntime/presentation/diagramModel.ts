// @ts-nocheck
import { readDiagramHierarchy } from '@mokrew/document/drawing/hierarchy-diagram';
import { canDeleteProcessNode, canInsertProcessNode } from '@mokrew/document/drawing/process-diagram';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { canSplitPptxDiagram } from './diagramSplit.js';
import { diagramAppearance } from './diagramAppearance.js';
import { diagramSource, drawingNamespace } from './diagramParts.js';
import { pptxRelationshipsFor } from './package.js';
import { allDescendants, attribute, elementChildren, elementText, firstChild, root } from './editorXmlSupport.js';

export function diagramText(body) {
  return elementChildren(body, 'p').map(paragraph => elementChildren(paragraph).map(node =>
    node.name.localName === 'br' ? '\n' : ['r', 'fld'].includes(node.name.localName) ? elementText(firstChild(node, 't')) : '').join('')).join('\n');
}
export function modelRecords(part) {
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

export function textShapes(records, drawing, id) {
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
  const source = diagramSource(graphic, context);
  if (!source) return undefined;
  const markup = Object.freeze(Object.fromEntries(Object.entries(source).filter(([, part]) => part).map(([slot, part]) => [
    slot, Object.freeze({
      partPath: part.partPath, syntax: freezePptxTextMarkup(part.document),
      relationships: Object.freeze(pptxRelationshipsFor(context.packageModel, part.partPath)),
    }),
  ])));
  return { diagram: projectPptxDiagramMarkup(markup, parseDrawing), diagramMarkup: markup };
}

export function projectPptxDiagramMarkup(markup, parseDrawing) {
  const parts = Object.fromEntries(Object.entries(markup).map(([slot, part]) => [slot, {
    ...part, element: root(processMarkupCompatibility(part.syntax, SUPPORTED_PPTX_NAMESPACES)),
  }]));
  const records = modelRecords(parts.data.element);
  const drawing = parts.drawing?.element;
  const tree = firstChild(drawing, 'spTree');
  const relationships = parts.drawing?.relationships ?? [];
  const shapes = tree ? parseDrawing(tree, new Map(relationships.map(relation => [relation.id, relation]))) : [];
  const group = firstChild(firstChild(tree, 'grpSpPr'), 'xfrm');
  const offset = firstChild(group, 'chOff') ?? firstChild(group, 'off');
  const extent = firstChild(group, 'chExt') ?? firstChild(group, 'ext');
  const x = Number(attribute(offset, 'x')) || 0, y = Number(attribute(offset, 'y')) || 0;
  const width = Number(attribute(extent, 'cx')) || Math.max(1, ...shapes.map(shape => shape.bounds.x + shape.bounds.width - x));
  const height = Number(attribute(extent, 'cy')) || Math.max(1, ...shapes.map(shape => shape.bounds.y + shape.bounds.height - y));
  const layout = parts.layout?.element;
  const drawingIds = new Set(cachedShapes(drawing).filter(shape => firstChild(shape, 'txBody'))
    .map(shape => attribute(shape, 'modelId')));
  const matches = new Map();
  for (const item of records) if (drawingIds.has(item.id)) {
    const key = item.association ?? item.id;
    const views = matches.get(key) ?? [];
    views.push(item.id);
    matches.set(key, views);
  }
  const appearance = diagramAppearance(parts.data.element, drawing, layout, parts.colors?.element, parts.quickStyle?.element);
  const id = attribute(layout,'uniqueId');
  const supported = !!appearance.layout || id === 'urn:microsoft.com/office/officeart/2005/8/layout/hierarchy1'
    || id === 'urn:echoink:drawingml:layout/picture-caption-list/1';
  const nodes = records.filter(item => item.id).map(({ point, ...item }) => {
    const views = matches.get(item.id);
    const editable = supported && ['node', 'asst'].includes(item.type) && !!firstChild(point, 't') && !!views;
    return Object.freeze({ ...item, editable, ...(editable ? { drawingIds: Object.freeze(views) } : {}) });
  });
  const connections = modelConnections(parts.data.element);
  const ordered = orderSemanticLabels(nodes, connections);
  const labels = ordered.map(item => item.text).filter(Boolean);
  const hierarchy = supported && drawing ? readDiagramHierarchy(parts.data.element, drawing, { width, height }) : undefined;
  return Object.freeze({
    parts: Object.freeze(Object.fromEntries(Object.entries(parts).filter(([, part]) => part).map(([slot, part]) => [slot, part.partPath]))),
    nodes: Object.freeze(nodes), connections: Object.freeze(connections),
    semanticOrder: Object.freeze(ordered.map(item => item.id)),
    canInsert: supported && !!drawing && canInsertProcessNode(parts.data.element, drawing),
    canDelete: supported && !!drawing && canDeleteProcessNode(parts.data.element, drawing),
    canSplit: supported && !!drawing && canSplitPptxDiagram(drawing),
    ...(supported ? { appearance } : { readOnlyReason:'unsupported-diagram-layout', appearance:Object.freeze({}) }),
    ...(hierarchy ? { hierarchy: Object.freeze(hierarchy) } : {}),
    layout: layout && Object.freeze({ name: attribute(firstChild(layout, 'title'), 'val'),
      id: attribute(layout, 'uniqueId'), tree: layoutTree(firstChild(layout, 'layoutNode')) }),
    styleName: attribute(firstChild(parts.quickStyle?.element, 'title'), 'val'),
    colorName: attribute(firstChild(parts.colors?.element, 'title'), 'val'),
    labels: Object.freeze(labels), drawing: Object.freeze(shapes), viewport: Object.freeze({ x, y, width, height }),
  });
}
