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
import { pptxDiagramSlots, type PptxDiagramPartSlot } from '../ast/diagramCreation.js';
import type {
  PresentationDrawing, PresentationEdit, PresentationNamespaces, PresentationSlide,
  PresentationSnapshot,
} from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlXmlDocument } from '@mokrew/document/opc/ooxml/index';
import { changeDiagramHierarchy, deleteDiagramHierarchyNode, insertDiagramHierarchyNode, setPptxDiagramBranchLayout } from '@mokrew/document/drawing/hierarchy-diagram';
import { deleteProcessNode, insertProcessNode, movePptxProcessNode } from '@mokrew/document/drawing/process-diagram';
import { cloneOoxmlNode, ooxmlElement, ooxmlName, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { replaceDiagramNodePicture } from './diagramPicture.js';
import { splitSharedDiagramMarkup } from './diagramChangePlan.js';
import { allocatePptxNativeId, PPTX_MAX_SHAPE_ID } from '../ast/nodeIdentity.js';
import { freezePptxTextMarkup, replacePptxDiagramNodes } from '../ast/textBody.js';
import { readPptxResourceBytes } from '../ast/resourceBytes.js';
import { drawingNamespaces, pptxDrawingMarkupProfile } from '../ast/drawingCreation.js';
import { editDiagramAppearance, refreshDiagramColors, reflectProcess, ensureViewport } from '../presentation/diagramAppearance.js';
import { diagramText, modelRecords, textShapes } from '../presentation/diagramModel.js';
import { resolveDiagramDrawing } from '../presentation/diagramText.js';
import { makePptxDiagramTextBox, makePptxDiagramSplitGroup, rebasePptxDiagramSplitRelationships } from '../presentation/diagramSplit.js';
import { parsePptxShapeTree, projectPptxDiagramDrawingMarkup } from '../presentation/drawingModel.js';
import { allDescendants, attribute, elementChildren, firstChild, insertBeforeNamedChildren, paragraphAlignment, removeFillChildren,
  root, setElementText, setLine, setSolidFill, solidFillElement, textElement, validateColor } from '../presentation/editorXmlSupport.js';

export const diagramEditCommands = new Set([
  'presentation.setDiagramNodeText', 'presentation.insertDiagramNode', 'presentation.deleteDiagramNode', 'presentation.changeDiagramNodeLevel',
  'presentation.setDiagramLayout', 'presentation.setDiagramPalette', 'presentation.resetDiagramStyle',
]);

export function editPptxDiagramAst(ast: PresentationSnapshot, slide: PresentationSlide, shape: PresentationDrawing, command: PresentationEdit, sourceEntries: OoxmlArchiveEntries) {
  if (shape.diagram?.readOnlyReason) throw new Error('Unsupported PPTX diagram layout is read-only');
  const original: import('../presentation/diagramModel.js').DiagramMarkup | undefined = shape.diagramMarkup;
  if (!shape.diagram || !original?.drawing || !original.data) throw new Error('Native diagram source or drawing is unavailable');
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  // Node text and embedded pictures affect only the logical and cached
  // drawing records. Keep the immutable style and layout parts by identity.
  const nodeOnly = command.kind === 'presentation.setDiagramNodeText' || command.kind === 'presentation.replaceImage';
  const targeted = nodeOnly && command.anchor === undefined && command.format === undefined &&
    Object.isFrozen(original.data.syntax) && Object.isFrozen(original.drawing.syntax);
  const docs = Object.fromEntries(Object.entries(original).map(([slot, part]) => {
    if (targeted) return [slot, part.syntax] as const;
    // A picture held only by the drawing has no image relationship in the
    // model. Its existing syntax can be inspected directly. The picture edit
    // still checks the model for dangling and conflicting image sources.
    const modelReadOnly = command.kind === 'presentation.replaceImage' && slot === 'data' &&
      !part.relationships.some(relation => relation.type.endsWith('/image'));
    const mutable = !nodeOnly || slot === 'drawing' || slot === 'data' && !modelReadOnly;
    return [slot, mutable ? cloneOoxmlNode(part.syntax) : part.syntax] as const;
  }));
  const parts = Object.fromEntries(Object.entries(docs).map(([slot, doc]) => [slot, root(doc)] as const));
  const { data, drawing } = parts;
  if (!data || !drawing) throw new Error('Native diagram source or drawing is unavailable');
  const previousDiagram = shape.diagram;
  const viewport = { ...previousDiagram.viewport, pptxBranchLayout: true };
  const editProcess = (action: () => void) => {
    const reverse = previousDiagram.appearance.direction === 'rtl';
    if (reverse) reflectProcess(drawing, viewport);
    action();
    if (reverse) reflectProcess(drawing, viewport);
  };
  let edited: PptxDiagramPartSlot[], picture: ReturnType<typeof replaceDiagramNodePicture> | undefined;
  const nodeId = command.nodeId;
  switch (command.kind) {
    case 'presentation.replaceImage':
      picture=replaceDiagramNodePicture(ast,slide,shape,docs,profile,command,sourceEntries,targeted);
      edited=pptxDiagramSlots.filter(slot => picture?.bindings[slot]);
      break;
    case 'presentation.setDiagramNodeText': {
      if (!nodeId) throw new TypeError('PPTX diagram node ID is required');
      if (command.anchor !== undefined && typeof command.anchor !== 'string') throw new TypeError('Invalid PPTX diagram anchor');
      const aligned = command.anchor !== undefined && setNodeAnchor(data, drawing, nodeId, command.anchor);
      const formatted = command.format !== undefined && setNodeFormat(data, drawing, nodeId, command.format, profile);
      const renamed = ((command.anchor === undefined && command.format === undefined) || command.text !== undefined)
        && editText(data, drawing, nodeId, command.text, profile, false, targeted ? docs : undefined);
      edited = aligned || formatted || renamed ? ['data', 'drawing'] : [];
      break;
    }
    case 'presentation.insertDiagramNode':
      if (!nodeId || typeof command.position !== 'string') throw new TypeError('Select a valid SmartArt insertion position');
      if (shape.diagram.hierarchy) {
        const { position } = command;
        if (position !== 'before' && position !== 'after' && position !== 'child' && position !== 'parent') throw new TypeError('Select a valid SmartArt insertion position');
        const id = insertDiagramHierarchyNode(data, drawing, viewport, {nodeId,position});
        editText(data, drawing, id, command.text, profile, command.emptyNode === true);
      } else {
        if (!['before', 'after'].includes(command.position)) throw new TypeError('Select a valid SmartArt insertion position');
        const text = command.text;
        if (typeof text !== 'string') throw new TypeError('PPTX diagram text must be a string');
        const blank = command.emptyNode === true && text === '';
        const previous = blank && new Set(modelRecords(data).map(item => item.id));
        editProcess(() => insertProcessNode(data, drawing, blank ? '[Text]' : text,
          { id: nodeId, before: command.position === 'before' }));
        if (previous) {
          const records = modelRecords(data);
          const node = records.find(item => item.type === 'node' && !previous.has(item.id));
          if (!node) throw new Error('Inserted SmartArt node was not found');
          replaceText(firstChild(node.point, 't'), '', profile);
          for (const card of textShapes(records, drawing, node.id)) replaceText(firstChild(card, 'txBody'), '', profile);
        }
      }
      edited = ['data', 'drawing'];
      break;
    case 'presentation.deleteDiagramNode':
      if (!nodeId) throw new TypeError('PPTX diagram node ID is required');
      if (shape.diagram.hierarchy) deleteDiagramHierarchyNode(data, drawing, viewport, nodeId);
      else editProcess(() => deleteProcessNode(data, drawing, nodeId));
      edited = ['data', 'drawing'];
      break;
    case 'presentation.changeDiagramNodeLevel':
      if (!nodeId || !command.direction) throw new TypeError('PPTX diagram node ID and level direction are required');
      if (command.draftText !== undefined) editText(data,drawing,nodeId,command.draftText,profile);
      if (command.parentId !== undefined) {
        const levels = new Map((shape.diagram.hierarchy ?? []).map(item => [item.id, item.parentId]));
        for (let id: string | undefined = command.parentId; id; id = levels.get(id)) {
          if (id === nodeId) throw new Error('A SmartArt node cannot be moved below its descendant (cycle)');
        }
        throw new Error('Change the level by direction only, without an explicit parent');
      }
      if (!shape.diagram.hierarchy && ['earlier','later'].includes(command.direction)) {
        editProcess(() => movePptxProcessNode(data,drawing,nodeId,command.direction === 'earlier' ? -1 : 1));
      } else {
        const { direction } = command;
        if (direction !== 'earlier' && direction !== 'later' && direction !== 'promote' && direction !== 'demote') {
          throw new TypeError('Invalid SmartArt hierarchy direction');
        }
        changeDiagramHierarchy(data, drawing, viewport, { nodeId, direction });
      }
      edited = ['data', 'drawing'];
      break;
    default:
      if (command.kind === 'presentation.setDiagramLayout' && command.branchLayout !== undefined) {
        if (!nodeId) throw new TypeError('PPTX diagram branch layout requires a node ID');
        const layout = command.branchLayout;
        if (layout !== 'std' && layout !== 'hang' && layout !== 'l' && layout !== 'r') throw new TypeError('Invalid SmartArt branch layout');
        edited = setPptxDiagramBranchLayout(data, drawing, viewport, nodeId, layout) ? ['data', 'drawing'] : [];
        if (edited.length) ensureViewport(drawing, viewport, profile);
      } else edited = editDiagramAppearance(parts, viewport, profile, command);
  }
  if (!edited.length) return undefined;
  if (['presentation.insertDiagramNode','presentation.deleteDiagramNode','presentation.changeDiagramNodeLevel'].includes(command.kind ?? ''))
    refreshDiagramColors(data,drawing);
  const revised = Object.freeze(Object.fromEntries(Object.entries(original).map(([slot, part]) => [
    slot, edited.some(name => name === slot) ? Object.freeze({ ...part,...picture?.bindings[slot], syntax: targeted ? docs[slot] ?? part.syntax : freezePptxTextMarkup(docs[slot] ?? part.syntax) }) : part,
  ])));
  const markup = splitSharedDiagramMarkup(ast,slide,shape,revised,edited);
  const diagram = projectCurrentPptxDiagram(picture?{...ast,...picture.resources}:ast,slide,markup,sourceEntries);
  return Object.freeze({ diagram, diagramMarkup: markup,...(picture?{resources:picture.resources}:{}),
    diagramChangedSlots: Object.freeze([...new Set([...(shape.diagramChangedSlots ?? []), ...edited])]),
  });
}

export function splitPptxDiagramAst(ast: PresentationSnapshot, slide: PresentationSlide, shape: PresentationDrawing, sourceEntries: OoxmlArchiveEntries, target = 'shapes') {
  if (!['shapes','text'].includes(target)) throw new Error('Unknown SmartArt conversion target');
  const drawing = shape.diagramMarkup?.drawing;
  if (!shape.diagram || !drawing) throw new Error('Native diagram drawing is unavailable');
  const profile = pptxDrawingMarkupProfile(ast.source.conformance);
  const activePart = (part?: import('../presentation/diagramModel.js').DiagramMarkup[string]) => part && root(processMarkupCompatibility(part.syntax, SUPPORTED_PPTX_NAMESPACES));
  const { drawing: active } = resolveDiagramDrawing(modelRecords(activePart(shape.diagramMarkup.data)),
    root(processMarkupCompatibility(drawing.syntax, SUPPORTED_PPTX_NAMESPACES)), activePart(shape.diagramMarkup.quickStyle));
  const reserved = new Set(['1', ...(ast.authoredShapeIdsBySlide?.[slide.id] ?? []),
    ...(ast.retiredIdentities.shapes[slide.id] ?? [])]);
  const collect = (item: PresentationDrawing) => {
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
  const group = target === 'text' ? makePptxDiagramTextBox(shape, profile)
    : makePptxDiagramSplitGroup(active, shape, shape.diagram.viewport, profile, allocate);
  const declarations = new Map(drawingNamespaces(profile).map(item => [item.name.localName, item]));
  for (const item of root(drawing.syntax).attributes) {
    if (item.name.namespaceUri === OOXML_NAMESPACE.xmlns && !declarations.has(item.name.localName)) {
      declarations.set(item.name.localName, item);
    }
  }
  group.attributes.push(...declarations.values());
  const slideRelations = ast.importedRelationships?.[slide.partPath] ?? ast.source.relationshipSets.find((set) => set.sourcePart === slide.partPath)?.relationships ?? [];
  const { dependencies } = rebasePptxDiagramSplitRelationships(group, drawing.relationships, slideRelations, slide.partPath);
  const syntax = freezePptxTextMarkup(group);
  const textBoxes: Record<string, { syntax: OoxmlXmlElement; inheritedListStyles: readonly OoxmlXmlElement[]; inheritedBoxProperties: object }> = {};
  const [projection] = parsePptxShapeTree({
    ...projectionContext(ast, slide, sourceEntries, dependencies), shapeTree: { children: [syntax] }, relationships: dependencies,
    captureTextBody(id, body) {
      if (!id || !body) return;
      textBoxes[id] = Object.freeze({ syntax: freezePptxTextMarkup(body),
        inheritedListStyles: Object.freeze([]), inheritedBoxProperties: Object.freeze({}) });
    },
  });
  const nodeIds: string[] = [];
  const decorate = (item: PresentationDrawing, original?: PresentationDrawing) : PresentationDrawing => {
    const nodeId = 'pptx:shape:' + slide.id + ':' + item.id;
    nodeIds.push(nodeId);
    return Object.freeze({ ...item, ...(original ? {
      title: original.title, description: original.description, clickAction: original.clickAction, hoverAction: original.hoverAction,
    } : {}), meta: createNodeMeta(original ? { ...original.meta, dirtyState: 'modified' } : { nodeId, dirtyState: 'created' }),
    ...(item.children ? { children: Object.freeze(item.children.map(child => decorate(child))) } : {}) });
  };
  if (!projection) throw new Error('PPTX diagram projection is missing');
  return { group: decorate(projection, shape), nodeIds, textBoxes,
    edit: Object.freeze({ kind:'splitDiagram', slideId:slide.id, shapeId:shape.id, syntax, relationships:Object.freeze(dependencies) }) };
}

export function projectCurrentPptxDiagram(ast: PresentationSnapshot, slide: PresentationSlide, markup: import('../presentation/diagramModel.js').DiagramMarkup, sourceEntries: OoxmlArchiveEntries) {
  return projectPptxDiagramDrawingMarkup(markup, projectionContext(ast, slide, sourceEntries, markup.drawing?.relationships));
}

function projectionContext(ast: PresentationSnapshot, slide: PresentationSlide, sourceEntries: OoxmlArchiveEntries, relationships: readonly import('@mokrew/document/opc/ooxml/index').OoxmlPackageRelationship[] = []) {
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
    entries, relationshipMap: new Map(relationships.map(item => [item.id, item])),
    packageModel: { relationshipSets: ast.source.relationshipSets,
      contentTypes: { ...ast.source.contentTypes, overrides, overrideKeys: new Map<string,string>() } },
    addResource: (part: string) => part, theme: slide.theme,
  };
}

function setNodeAnchor(model: OoxmlXmlElement | undefined, drawing: OoxmlXmlElement | undefined, nodeId: string, anchor: string) {
  const values = new Map([['top','t'], ['middle','ctr'], ['bottom','b']]);
  if (!values.has(anchor)) throw new TypeError('Invalid SmartArt text alignment');
  const records = modelRecords(model);
  const selected = records.find(item => item.id === nodeId && ['node','asst'].includes(item.type));
  const linked = textShapes(records, drawing, nodeId);
  if (!selected || !linked.length) throw new Error('PPTX diagram node has no matching editable drawing text');
  let changed = false;
  for (const body of [firstChild(selected.point, 't'), ...linked.map(shape => firstChild(shape, 'txBody'))]) {
    const properties = firstChild(body, 'bodyPr');
    if (!properties) throw new Error('Missing SmartArt node text properties');
    if (attribute(properties,'anchor') === values.get(anchor)) continue;
    setOoxmlAttribute(properties, ooxmlName('', 'anchor', ''), values.get(anchor));
    changed = true;
  }
  return changed;
}

function editText(model: OoxmlXmlElement | undefined, drawing: OoxmlXmlElement | undefined, nodeId: string, value: string | undefined, profile: Pick<PresentationNamespaces, 'presentationml' | 'drawingml' | 'relationshipAttributes'>, allowEmpty = false, docs?: Record<string, OoxmlXmlDocument>) {
  const records = modelRecords(model);
  const selected = records.find(item => item.id === nodeId && ['node', 'asst'].includes(item.type));
  if (!selected) throw new Error('PPTX diagram semantic node does not exist');
  const body = firstChild(selected.point, 't');
  const linked = textShapes(records, drawing, selected.id);
  if (!body || !linked.length) throw new Error('PPTX diagram node has no matching editable drawing text');
  if (typeof value !== 'string' || (!value.trim() && !(allowEmpty && value === '')) || value.length > 4096 || /[\x00-\x1f]/u.test(value)) {
    throw new TypeError('PPTX diagram text must contain 1–4096 printable characters');
  }
  if (selected.text === value && linked.every(shape => diagramText(firstChild(shape, 'txBody')) === value)) return false;
  const cached = linked.map(shape => firstChild(shape, 'txBody'));
  if (docs) {
    const rewrite = (source: OoxmlXmlDocument | undefined, bodies: (OoxmlXmlElement | undefined)[]) => {
      if (!source) throw new Error('Missing diagram part');
      return replacePptxDiagramNodes(source, new Map(bodies.map(target => {
        if (!target) throw new Error('Missing diagram text');
        const edited = cloneOoxmlNode(target);
        replaceText(edited, value, profile);
        return [target, edited] as const;
      })));
    };
    docs.data = rewrite(docs.data, [body]);
    docs.drawing = rewrite(docs.drawing, cached);
  } else {
    replaceText(body, value, profile);
    for (const target of cached) replaceText(target, value, profile);
  }
  return true;
}

function replaceText(body: OoxmlXmlElement | undefined, value: string, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const runs = allDescendants(body).filter(node => node.name.namespaceUri === profile.drawingml && node.name.localName === 'r');
  const targets = runs.map(run => firstChild(run, 't')).filter(target => target !== undefined);
  if (!targets.length) {
    const paragraph = firstChild(body, 'p');
    if (!paragraph) throw new Error('PPTX diagram text body has no editable paragraph');
    const run: OoxmlXmlElement = { kind: 'element', name: ooxmlName('a','r',profile.drawingml), attributes: [],
      children: [textElement(value, profile)] };
    const ending = firstChild(paragraph, 'endParaRPr');
    paragraph.children.splice(ending ? paragraph.children.indexOf(ending) : paragraph.children.length, 0, run);
    return;
  }
  for (const [index, target] of targets.entries()) setElementText(target, index === 0 ? value : '');
}

function setNodeFormat(model: OoxmlXmlElement | undefined, drawing: OoxmlXmlElement | undefined, nodeId: string, format: NonNullable<PresentationEdit['format']>, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>) {
  const keys = ['fill','line','textColor','fontFamily','fontSize','bold','italic','underline','alignment'];
  if (!format || typeof format !== 'object' || !Object.keys(format).length || Object.keys(format).some(key => !keys.includes(key)))
    throw new TypeError('Unsupported SmartArt node formatting');
  const records = modelRecords(model);
  const selected = records.find(node => node.id === nodeId && ['node','asst'].includes(node.type));
  const cards = textShapes(records, drawing, nodeId);
  if (!selected || !cards.length) throw new Error('PPTX diagram node has no matching editable drawing text');
  const a = (name: string) => ooxmlElement(ooxmlName('a',name,profile.drawingml));
  const set = (node: OoxmlXmlElement,key: string,value: string | number) => setOoxmlAttribute(node,ooxmlName('',key,''),String(value));
  const before = JSON.stringify([selected.point,cards]);
  const first = (parent: OoxmlXmlElement,name: string) => {
    const existing = firstChild(parent,name);
    if (existing) return existing;
    const created = a(name);
    parent.children.unshift(created);
    return created;
  };
  const {fill,line,textColor,fontFamily,fontSize,alignment} = format;
  for (const paint of [fill,line,textColor]) if (paint != null) {
    if (paint.kind && !['solid','none'].includes(paint.kind)) throw new TypeError('Unsupported SmartArt node paint');
    if (paint.kind !== 'none' && !paint.scheme) validateColor(paint.color);
  }
  if (line?.width !== undefined && (!(line.width > 0) || line.width > 1584)) throw new TypeError('Invalid SmartArt outline width');
  if (fontFamily !== undefined && (typeof fontFamily !== 'string' || !fontFamily.trim() || fontFamily.length > 128 || /[\0-\x1f]/u.test(fontFamily)))
    throw new TypeError('Invalid SmartArt node font family');
  if (fontSize !== undefined && (!Number.isFinite(fontSize) || fontSize < 1 || fontSize > 4000)) throw new TypeError('Invalid SmartArt node font size');
  for (const key of ['bold','italic','underline'] as const) if (format[key] !== undefined && typeof format[key] !== 'boolean')
    throw new TypeError('Invalid SmartArt run property ' + key);
  if (fill !== undefined || line !== undefined) {
    let logical = firstChild(selected.point,'spPr');
    if (!logical) {
      logical = ooxmlElement(ooxmlName(selected.point.name.prefix,'spPr',selected.point.name.namespaceUri));
      insertBeforeNamedChildren(selected.point,logical,['t','extLst']);
    }
    for (const properties of [logical,...cards.map(card=>firstChild(card,'spPr'))]) {
      if (!properties) throw new Error('PPTX SmartArt shape properties are missing');
    if (fill !== undefined) setSolidFill(properties,fill,profile);
      if (line !== undefined) {
        if (!line || line.kind === 'none') {
          setLine(properties,{},profile);
          const border = firstChild(properties, 'ln');
        if (border) setSolidFill(border,null,profile);
        } else setLine(properties,{...line,color:line.color ?? '#000000'},profile);
      }
    }
  }
  const runs = (['textColor','fontFamily','fontSize','bold','italic','underline'] as const).some(key => format[key] !== undefined);
  if (runs || alignment !== undefined) {
    for (const body of [firstChild(selected.point,'t'), ...cards.map(card=>firstChild(card,'txBody'))]) {
      for (const paragraph of elementChildren(body,'p')) {
        if (alignment !== undefined) set(first(paragraph,'pPr'),'algn',paragraphAlignment(alignment));
        if (!runs) continue;
        const fragments = elementChildren(paragraph).filter(node => ['r','fld'].includes(node.name.localName));
        const properties = fragments.map(fragment=>first(fragment,'rPr'));
        if (!properties.length) {
          const defaults = first(paragraph,'pPr');
          let style = firstChild(defaults,'defRPr');
          if (!style) {
            style = a('defRPr');
            insertBeforeNamedChildren(defaults,style,['extLst']);
          }
          properties.push(style);
        }
        for (const style of properties) {
          if (fontSize !== undefined) set(style,'sz',Math.round(fontSize * 100));
          if (format.bold !== undefined) set(style,'b',Number(format.bold));
          if (format.italic !== undefined) set(style,'i',Number(format.italic));
          if (format.underline !== undefined) set(style,'u',format.underline ? 'sng' : 'none');
          if (fontFamily !== undefined) for (const script of ['latin','ea']) {
            let font = firstChild(style,script);
            if (!font) {
              font = a(script);
              insertBeforeNamedChildren(style,font,[...(script === 'latin'?['ea']:[]),'cs','sym','hlinkClick','hlinkMouseOver','rtl','extLst']);
            }
            set(font,'typeface',fontFamily.trim());
          }
          if (textColor !== undefined) {
            removeFillChildren(style);
            const paint = solidFillElement(textColor.scheme?'#000000':validateColor(textColor.color),textColor.transparency,profile,textColor.scheme);
            const lineNode = firstChild(style,'ln');
            style.children.splice(lineNode ? style.children.indexOf(lineNode)+1 : 0,0,paint);
          }
        }
      }
    }
  }
  return before !== JSON.stringify([selected.point,cards]);
}
