import type { PresentationDrawing } from '../presentationTypes.js';
import type { OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { pptxDiagramComposites, pptxDiagramLayoutId } from '@mokrew/pptx-shared/pptx-diagram-layouts';
import { readDiagramHierarchy } from '@mokrew/document/drawing/hierarchy-diagram';
import { canDeleteProcessNode, canInsertProcessNode } from '@mokrew/document/drawing/process-diagram';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { hasPptxCompatibilityMarkup } from '../parser/markup.js';
import { canSplitPptxDiagram } from './diagramSplit.js';
import { readPptxDiagramLayout } from './diagramLayout.js';
import { diagramAppearance, logicalProcessDrawing } from './diagramAppearance.js';
import { diagramSource } from './diagramParts.js';
import { pptxRelationshipsFor } from './package.js';
import { attribute, elementChildren, firstChild, root } from './editorXmlSupport.js';

import { diagramExtensions, diagramTints } from './diagramExtensions.js';
import { cachedShapes, diagramText, resolveDiagramDrawing } from './diagramText.js';
export { diagramText } from './diagramText.js';

export function modelRecords(part: OoxmlXmlElement | undefined) {
  return elementChildren(firstChild(part, 'ptLst'), 'pt').map(point => {
    const properties = firstChild(point, 'prSet');
    return {
      id: attribute(point, 'modelId'), type: attribute(point, 'type') ?? 'node',
      association: attribute(properties, 'presAssocID'), presentationName: attribute(properties, 'presName'),
      ...(properties ? {
        placeholder: ['1', 'true'].includes(attribute(properties, 'phldr')!),
        coherent3DOff: ['1', 'true'].includes(attribute(properties, 'coherent3DOff')!),
      } : {}),
      text: diagramText(firstChild(point, 't')), point,
    };
  });
}

export function textShapes(records: any[], drawing: OoxmlXmlElement | undefined, id: string | undefined) {
  const ids = new Set([id, ...records.filter(item => item.association === id).map(item => item.id)]);
  return cachedShapes(drawing).filter(shape => ids.has(attribute(shape as OoxmlXmlElement, 'modelId'))
    && firstChild(shape as OoxmlXmlElement, 'txBody'));
}

function modelConnections(part: OoxmlXmlElement) {
  return elementChildren(firstChild(part, 'cxnLst'), 'cxn').map(link => Object.freeze({
    id: attribute(link, 'modelId'), type: attribute(link, 'type') ?? 'parOf',
    sourceId: attribute(link, 'srcId'), destinationId: attribute(link, 'destId'),
    sourceOrder: Number(attribute(link, 'srcOrd') ?? 0), destinationOrder: Number(attribute(link, 'destOrd') ?? 0),
  }));
}

function orderSemanticLabels(nodes: Record<string, any>[] | undefined, connections: any[]) {
  const labels = nodes!.filter(node => ['node', 'asst'].includes(node.type));
  const byId = new Map(labels.map(node => [node.id, node]));
  const children = new Map();
  for (const edge of connections) {
    if (edge.type !== 'parOf' || !byId.has(edge.destinationId)) continue;
    const group = children.get(edge.sourceId) ?? [];
    group.push(edge);
    children.set(edge.sourceId, group);
  }
  const seen = new Set();
  const output: any[] = [];
  const visit = (id: string, depth = 0) => {
    if (seen.has(id) || depth > 64) return;
    seen.add(id);
    const node = byId.get(id);
    if (node) output.push(node);
    for (const edge of [...(children.get(id) ?? [])].sort((left, right) => left.sourceOrder - right.sourceOrder)) visit(edge.destinationId, depth + 1);
  };
  for (const root of nodes!.filter(node => node.type === 'doc')) visit(root.id);
  for (const label of labels) visit(label.id);
  return output;
}

export function parsePptxDiagram(graphic: OoxmlXmlElement | undefined, context: Record<string, any>, parseDrawing: any, readColor: any) {
  const source = diagramSource(graphic, context);
  if (!source) return undefined;
  const markup = Object.freeze(Object.fromEntries(Object.entries(source).filter(([, part]) => part).map(([slot, part]) => [
    slot, Object.freeze({
      partPath: part!.partPath, syntax: freezePptxTextMarkup(part!.document),
      relationships: Object.freeze(pptxRelationshipsFor(context.packageModel, part!.partPath)),
    }),
  ])));
  return { diagram: projectPptxDiagramMarkup(markup, parseDrawing, readColor, source), diagramMarkup: markup };
}

// Compatibility processing is independent of slide theme. Reuse only
// read-only, frozen design markup from the native source. Edits that replace
// markup get a new key. Each projection still resolves colors for its slide.
const designElements = new WeakMap();
function diagramPartElement(part: Record<string, any>, slot: string, parsed: Record<string, any>) {
  const syntax = part.syntax;
  const design = (slot === 'layout' || slot === 'quickStyle' || slot === 'colors') && Object.isFrozen(syntax);
  const cached = design && designElements.get(syntax);
  if (cached) return cached;
  // These parts are read-only here. Without compatibility markup the AST
  // already is the active tree. resolveDiagramDrawing owns its mutable copy.
  const element = parsed?.[slot]?.element ?? root(Object.isFrozen(syntax) && !hasPptxCompatibilityMarkup(syntax)
    ? syntax : processMarkupCompatibility(syntax, SUPPORTED_PPTX_NAMESPACES));
  if (design && element) designElements.set(syntax, element);
  return element;
}

export function projectPptxDiagramMarkup(markup: Record<string, any>, parseDrawing: (...args: any[]) => any, readColor: any, parsed?: any) {
  const parts = Object.fromEntries(Object.entries(markup).map(([slot, part]) => [slot, {
    ...part, element: diagramPartElement(part, slot, parsed),
  }]));
  const records = modelRecords(parts.data.element);
  const drawing = parts.drawing?.element;
  const resolved = drawing && resolveDiagramDrawing(records as Parameters<typeof resolveDiagramDrawing>[0], drawing, parts.quickStyle?.element);
  const tree = firstChild(resolved?.drawing, 'spTree');
  const relationships = parts.drawing?.relationships ?? [];
  const native = root(markup.data.syntax);
  const extensionProperties = diagramExtensions(native as Parameters<typeof diagramExtensions>[0],readColor);
  const tints = extensionProperties?.recolorImages && diagramTints(native as Parameters<typeof diagramTints>[0],parts.colors?.element,readColor);
  const rawShapes = tree ? parseDrawing(tree, new Map(relationships.map((relation: Record<string, unknown>) => [relation.id, relation]))) : [];
  const shapes = !tints ? rawShapes : rawShapes.map((shape: PresentationDrawing)=>{
    const diagramTint=shape.fill?.kind==='image' && tints.get(shape.diagramModelId);
    return !diagramTint ? shape : Object.freeze({...shape,fill:Object.freeze({...shape.fill,diagramTint})});
  });
  const group = firstChild(firstChild(tree, 'grpSpPr'), 'xfrm');
  const offset = firstChild(group, 'chOff') ?? firstChild(group, 'off');
  const extent = firstChild(group, 'chExt') ?? firstChild(group, 'ext');
  const x = Number(attribute(offset, 'x')) || 0, y = Number(attribute(offset, 'y')) || 0;
  const width = Number(attribute(extent, 'cx')) || Math.max(1, ...shapes.map((shape: PresentationDrawing) => shape.bounds.x + shape.bounds.width - x));
  const height = Number(attribute(extent, 'cy')) || Math.max(1, ...shapes.map((shape: PresentationDrawing) => shape.bounds.y + shape.bounds.height - y));
  const layout = parts.layout?.element;
  const drawingIds = new Set(cachedShapes(drawing).filter(shape => firstChild(shape as OoxmlXmlElement, 'txBody'))
    .map(shape => attribute(shape as OoxmlXmlElement, 'modelId')));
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
    || id === 'urn:mokrew:drawingml:layout/picture-caption-list/1'
    || id === 'urn:echoink:drawingml:layout/picture-caption-list/1'
    || Object.keys(pptxDiagramComposites).some(kind => id === pptxDiagramLayoutId(kind as Parameters<typeof pptxDiagramLayoutId>[0]));
  const anchors = new Map(shapes.filter((shape: PresentationDrawing) => shape.diagramModelId)
    .map((shape: PresentationDrawing) => [shape.diagramModelId, (shape.textBody?.properties as Record<string, any>)?.anchor]));
  const pointProperties = new Map(elementChildren(firstChild(native,'ptLst'),'pt')
    .map(point => [attribute(point,'modelId'), diagramExtensions(point as Parameters<typeof diagramExtensions>[0],readColor)]));
  const imageViews = new Map();
  for (const shape of shapes) {
    if (shape.fill?.kind !== 'image' || !shape.fill.resourceId || shape.fill.externalSource) continue;
    const images = imageViews.get(shape.diagramModelId) ?? [];
    images.push(shape);
    imageViews.set(shape.diagramModelId, images);
  }
  const nodes = records.filter(item => item.id).map(({ point, ...item }) => {
    const views = matches.get(item.id);
    const editable = supported && ['node', 'asst'].includes(item.type) && !!firstChild(point, 't') && !!views;
    const properties = pointProperties.get(item.id);
    const pictures = editable && imageViews.size ? [...new Set(views)].flatMap(id => imageViews.get(id) ?? []) : [];
    const picture=pictures.length===1 ? Object.freeze({resourceId:pictures[0].fill.resourceId,
      drawingId:pictures[0].diagramModelId}) : undefined;
    return Object.freeze({ ...item, editable, ...(picture ? {picture} : {}), ...(properties ? {extensionProperties:properties} : {}), ...(editable ? { drawingIds: Object.freeze(views), anchor: anchors.get(views[0]) ?? 'top' } : {}) });
  });
  const connections = modelConnections(parts.data.element);
  const ordered = orderSemanticLabels(nodes, connections);
  const labels = ordered.map(item => item.text).filter(Boolean);
  const process = supported && drawing && logicalProcessDrawing(appearance, drawing, { x, y, width, height });
  const hierarchy = supported && drawing ? readDiagramHierarchy(parts.data.element, drawing, { width, height, pptxBranchLayout: true }) : undefined;
  return Object.freeze({
    parts: Object.freeze(Object.fromEntries(Object.entries(parts).filter(([, part]) => part).map(([slot, part]) => [slot, part.partPath]))),
    ...(extensionProperties ? { extensionProperties } : {}),
    ...(resolved?.conflicts.length ? { textConflicts: resolved.conflicts } : {}),
    nodes: Object.freeze(nodes), connections: Object.freeze(connections),
    semanticOrder: Object.freeze(ordered.map(item => item.id)),
    canInsert: supported && !!drawing && canInsertProcessNode(parts.data.element, process),
    canDelete: supported && !!drawing && canDeleteProcessNode(parts.data.element, process),
    canSplit: supported && !!drawing && canSplitPptxDiagram(drawing),
    ...(supported ? { appearance } : { readOnlyReason:'unsupported-diagram-layout', appearance:Object.freeze({}) }),
    ...(hierarchy ? { hierarchy: Object.freeze(hierarchy) } : {}),
    layout: layout && Object.freeze({ name: attribute(firstChild(layout, 'title'), 'val'),
      id: attribute(layout, 'uniqueId'), tree: readPptxDiagramLayout(firstChild(layout, 'layoutNode')) }),
    styleName: attribute(firstChild(parts.quickStyle?.element, 'title'), 'val'),
    colorName: attribute(firstChild(parts.colors?.element, 'title'), 'val'),
    labels: Object.freeze(labels), drawing: Object.freeze(shapes), viewport: Object.freeze({ x, y, width, height }),
  });
}
