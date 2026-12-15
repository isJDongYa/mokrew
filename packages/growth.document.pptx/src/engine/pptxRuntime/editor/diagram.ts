// @ts-nocheck
import { changeDiagramHierarchy, deleteDiagramHierarchyNode, insertDiagramHierarchyNode } from '@mokrew/document/drawing/hierarchy-diagram';
import { deleteProcessNode, insertProcessNode } from '@mokrew/document/drawing/process-diagram';
import { cloneOoxmlNode } from '@mokrew/document/opc/ooxml/xmlAst';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { allocatePptxNativeId, PPTX_MAX_SHAPE_ID } from '../ast/nodeIdentity.js';
import { freezePptxTextMarkup } from '../ast/textBody.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { drawingNamespaces, pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { editDiagramAppearance } from '../presentation/diagramAppearance.js';
import { diagramText, modelRecords, textShapes } from '../presentation/diagramModel.js';
import { makePptxDiagramSplitGroup, rebasePptxDiagramSplitRelationships } from '../presentation/diagramSplit.js';
import { parsePptxShapeTree, projectPptxDiagramDrawingMarkup } from '../presentation/drawingModel.js';
import { allDescendants, firstChild, root, setElementText, textElement } from '../presentation/editorXmlSupport.js';

export const diagramEditCommands = new Set([
  'presentation.setDiagramNodeText', 'presentation.insertDiagramNode', 'presentation.deleteDiagramNode', 'presentation.changeDiagramNodeLevel',
  'presentation.setDiagramLayout', 'presentation.setDiagramPalette', 'presentation.resetDiagramStyle',
]);

export function editPptxDiagramAst(ast, slide, shape, command, sourceEntries) {
  if (shape.diagram?.readOnlyReason) throw new Error('Unsupported PPTX diagram layout is read-only');
  const original = shape.diagramMarkup;
  if (!original?.drawing || !original.data) throw new Error('Native diagram source or drawing is unavailable');
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const docs = Object.fromEntries(Object.entries(original).map(([slot, part]) => [slot, cloneOoxmlNode(part.syntax)]));
  const parts = Object.fromEntries(Object.entries(docs).map(([slot, doc]) => [slot, root(doc)]));
  const { data, drawing } = parts;
  const { viewport } = shape.diagram;
  let edited;
  switch (command.kind) {
    case 'presentation.setDiagramNodeText':
      edited = editText(data, drawing, command.nodeId, command.text, profile) ? ['data', 'drawing'] : [];
      break;
    case 'presentation.insertDiagramNode':
      if (shape.diagram.hierarchy) {
        if (!['before', 'after', 'child'].includes(command.position)) throw new TypeError('Select a valid SmartArt insertion position');
        const id = insertDiagramHierarchyNode(data, drawing, viewport, command);
        editText(data, drawing, id, command.text, profile);
      } else {
        if (!['before', 'after'].includes(command.position)) throw new TypeError('Select a valid SmartArt insertion position');
        insertProcessNode(data, drawing, command.text, { id: command.nodeId, before: command.position === 'before' });
      }
      edited = ['data', 'drawing'];
      break;
    case 'presentation.deleteDiagramNode':
      if (shape.diagram.hierarchy) deleteDiagramHierarchyNode(data, drawing, viewport, command.nodeId);
      else deleteProcessNode(data, drawing, command.nodeId);
      edited = ['data', 'drawing'];
      break;
    case 'presentation.changeDiagramNodeLevel':
      changeDiagramHierarchy(data, drawing, viewport, { nodeId: command.nodeId, direction: command.direction });
      edited = ['data', 'drawing'];
      break;
    default:
      edited = editDiagramAppearance(parts, viewport, profile, command);
  }
  if (!edited.length) return undefined;
  const markup = Object.freeze(Object.fromEntries(Object.entries(original).map(([slot, part]) => [
    slot, edited.includes(slot) ? Object.freeze({ ...part, syntax: freezePptxTextMarkup(docs[slot]) }) : part,
  ])));
  const diagram = projectCurrentPptxDiagram(ast, slide, markup, sourceEntries);
  return Object.freeze({ diagram, diagramMarkup: markup,
    diagramChangedSlots: Object.freeze([...new Set([...(shape.diagramChangedSlots ?? []), ...edited])]),
  });
}

export function splitPptxDiagramAst(ast, slide, shape, sourceEntries) {
  const drawing = shape.diagramMarkup?.drawing;
  if (!drawing) throw new Error('Native diagram drawing is unavailable');
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const active = root(processMarkupCompatibility(drawing.syntax, SUPPORTED_PPTX_NAMESPACES));
  const reserved = new Set(['1', ...(ast.authoredShapeIdsBySlide?.[slide.id] ?? []),
    ...(ast.retiredIdentities.shapes[slide.id] ?? [])]);
  const collect = item => {
    reserved.add(item.id);
    for (const child of item.children ?? []) collect(child);
    if (item.embeddedObject?.fallback) collect(item.embeddedObject.fallback);
  };
  slide.elements.forEach(collect);
  const allocate = () => {
    const id = allocatePptxNativeId(reserved, 1, PPTX_MAX_SHAPE_ID);
    reserved.add(id);
    return id;
  };
  const group = makePptxDiagramSplitGroup(active, shape, shape.diagram.viewport, profile, allocate);
  const declarations = new Map(drawingNamespaces(profile).map(item => [item.name.localName, item]));
  for (const item of root(drawing.syntax).attributes) {
    if (item.name.namespaceUri === OOXML_NAMESPACE.xmlns && !declarations.has(item.name.localName)) {
      declarations.set(item.name.localName, item);
    }
  }
  group.attributes.push(...declarations.values());
  const slideRelations = ast.importedRelationships?.[slide.partPath] ?? ast.source.relationshipSets.find(set => set.sourcePart === slide.partPath)?.relationships ?? [];
  const { dependencies } = rebasePptxDiagramSplitRelationships(group, drawing.relationships, slideRelations, slide.partPath);
  const syntax = freezePptxTextMarkup(group);
  const textBoxes = {};
  const [projection] = parsePptxShapeTree({
    ...projectionContext(ast, slide, sourceEntries, dependencies), shapeTree: { children: [syntax] }, relationships: dependencies,
    captureTextBody(id, body) {
      if (!id || !body) return;
      textBoxes[id] = Object.freeze({ syntax: freezePptxTextMarkup(body),
        inheritedListStyles: Object.freeze([]), inheritedBoxProperties: Object.freeze({}) });
    },
  });
  const nodeIds = [];
  const decorate = (item, original) => {
    const nodeId = 'pptx:shape:' + slide.id + ':' + item.id;
    nodeIds.push(nodeId);
    return Object.freeze({ ...item, ...(original ? {
      title: original.title, description: original.description, clickAction: original.clickAction, hoverAction: original.hoverAction,
    } : {}), meta: createNodeMeta(original ? { ...original.meta, dirtyState: 'modified' } : { nodeId, dirtyState: 'created' }),
    ...(item.children ? { children: Object.freeze(item.children.map(child => decorate(child))) } : {}) });
  };
  return { group: decorate(projection, shape), nodeIds, textBoxes,
    edit: Object.freeze({ kind:'splitDiagram', slideId:slide.id, shapeId:shape.id, syntax, relationships:Object.freeze(dependencies) }) };
}

export function projectCurrentPptxDiagram(ast, slide, markup, sourceEntries) {
  return projectPptxDiagramDrawingMarkup(markup, projectionContext(ast, slide, sourceEntries, markup.drawing?.relationships));
}

function projectionContext(ast, slide, sourceEntries, relationships = []) {
  const entries = new Map(sourceEntries);
  const overrides = { ...ast.source.contentTypes.overrides };
  for (const { resolvedTarget } of relationships) {
    if (!resolvedTarget) continue;
    const bytes = readPptxResourceBytes(ast, sourceEntries, resolvedTarget);
    if (bytes) entries.set(resolvedTarget, bytes);
    const mime = ast.resourceMimeTypes[resolvedTarget];
    if (mime) overrides['/' + resolvedTarget] = mime;
  }
  return {
    entries, packageModel: { relationshipSets: ast.source.relationshipSets,
      contentTypes: { ...ast.source.contentTypes, overrides, overrideKeys: new Map() } },
    addResource: part => part, theme: slide.theme,
  };
}

function editText(model, drawing, nodeId, value, profile) {
  const records = modelRecords(model);
  const selected = records.find(item => item.id === nodeId && ['node', 'asst'].includes(item.type));
  if (!selected) throw new Error('PPTX diagram semantic node does not exist');
  const body = firstChild(selected.point, 't');
  const linked = textShapes(records, drawing, selected.id);
  if (!body || !linked.length) throw new Error('PPTX diagram node has no matching editable drawing text');
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || /[\x00-\x1f]/u.test(value)) {
    throw new TypeError('PPTX diagram text must contain 1–4096 printable characters');
  }
  if (selected.text === value && linked.every(shape => diagramText(firstChild(shape, 'txBody')) === value)) return false;
  replaceText(body, value, profile);
  for (const shape of linked) replaceText(firstChild(shape, 'txBody'), value, profile);
  return true;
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
