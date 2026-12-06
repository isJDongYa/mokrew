// @ts-nocheck
import { posix as path } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { diagramSource, drawingNamespace, isDiagram, partDefinition, relationshipAttribute } from '../presentation/diagramParts.js';
import { pptxRelationshipsFor } from '../presentation/package.js';
import { rebasePptxDiagramSplitRelationships } from '../presentation/diagramSplit.js';
import { pptxDiagramCreationSlots } from '../ast/diagramCreation.js';
import { writePptxDeletedShape } from './deletedShape.js';
import { allocatePart, allocateRelationshipId, allDescendants, firstChild, firstDescendant, relativeTarget,
  findParent, referencedPptxRelationshipIds, requiredShape, root, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxDiagramCreation(entries, edit) {
  const context = slideEditContext(entries,edit.slideId);
  const { profile } = context.inspection;
  const source = requiredShape(context.slideRoot,edit.shapeId);
  const parent = findParent(context.slideRoot,source);
  if (parent?.name.localName !== 'spTree') throw new Error('SmartArt conversion requires native top-level shape syntax');
  const graphic = cloneOoxmlNode(edit.syntax);
  const identity = cloneOoxmlNode(firstDescendant(source,'cNvPr'));
  const slot = firstDescendant(graphic,'cNvPr');
  if (!identity || !slot) throw new Error('PPTX SmartArt source drawing has no identity');
  for (const name of ['id','name','title','descr']) setOoxmlAttribute(identity,ooxmlName('',name,''),edit.identity[name]);
  Object.assign(slot,identity);
  const existingParts = new Set([...entries.keys()].map(path=>path.toLowerCase()));
  const overrides = {};
  const relations = [];
  const ids = new Set(context.slide.relationships.map(link=>link.id));
  const anchor = firstDescendant(graphic,'relIds');
  const markers = {data:'dm',layout:'lo',quickStyle:'qs',colors:'cs'};
  for (const [key,part] of Object.entries(edit.markup)) {
    const format = pptxDiagramCreationSlots[key];
    if (existingParts.has(part.partPath.toLowerCase())) throw new Error('PPTX diagram part already exists: ' + part.partPath);
    existingParts.add(part.partPath.toLowerCase());
    overrides[part.partPath] = format.contentType;
    writeArchiveText(entries,part.partPath,serializeOoxmlXml(part.syntax));
    if (!markers[key]) continue;
    const base = edit.relationshipIds[key];
    let id = base;
    for (let index=1; ids.has(id); index++) id = base + '_' + index;
    ids.add(id);
    setOoxmlAttribute(anchor,ooxmlName('r',markers[key],profile.relationshipAttributes),id);
    relations.push({id,type:profile.documentRelationships+'/'+format.type,
      target:relativeTarget(context.slide.partPath,part.partPath),targetMode:'Internal'});
  }
  for (const part of Object.values(edit.markup)) {
    if (!part.relationships.length) continue;
    const upsert=part.relationships.map(relation=>{
      if (relation.targetMode === 'External') return relation;
      if (!entries.has(relation.resolvedTarget)) throw new Error('PPTX diagram picture dependency was not materialized: ' + relation.resolvedTarget);
      return {...relation,target:relativeTarget(part.partPath,relation.resolvedTarget)};
    });
    updateOoxmlRelationships(entries,part.partPath,{upsert});
  }
  updateOoxmlContentTypes(entries,{overrides});
  updateOoxmlRelationships(entries,context.slide.partPath,{upsert:relations});
  const retired = new Set(referencedPptxRelationshipIds(source));
  parent.children.splice(parent.children.indexOf(source),1,graphic);
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
  for (const shapeId of edit.sourceIds.slice(1)) {
    for (const id of writePptxDeletedShape(entries,{slideId:edit.slideId,shapeId,removedShapeIds:[shapeId]})) retired.add(id);
  }
  return retired;
}

export function writePptxDiagram(entries, slideId, shapeId, markup, slots) {
  const context = slideEditContext(entries, slideId);
  const frame = requiredShape(context.slideRoot, shapeId);
  const parts = diagramSource(firstDescendant(frame, 'graphicData'), {
    ...context, packageModel: context.inspection.packageModel,
    relationshipMap: new Map(context.slide.relationships.map(relation => [relation.id, relation])),
  });
  if (!parts?.drawing || !parts.data) throw new Error('PPTX diagram source or drawing is unavailable at save');
  const desired = new Set(slots);
  for (const slot of desired) {
    if (!parts[slot] || !markup[slot]) throw new Error('PPTX diagram part is unavailable at save: ' + slot);
    parts[slot].document = cloneOoxmlNode(markup[slot].syntax);
  }
  const drawingRelationId = parts.drawing.relation.id;
  const current = preserveDiagramSiblings(context, frame, parts);
  preserveAppearanceSiblings(context, frame, parts, slots, current);
  if (parts.drawing.partPath !== parts.drawing.relation.resolvedTarget) for (const slot of ['data', 'drawing']) desired.add(slot);
  else {
    // The authored source can move during a snapshot copy. Keep the current owner-local cache ID.
    const extension = drawingExtension(parts.data.document);
    if (extension) setOoxmlAttribute(extension, ooxmlName('', 'relId', ''), drawingRelationId);
  }
  for (const slot of desired) {
    const part = parts[slot];
    writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
  }
}

function drawingExtension(document) {
  return allDescendants(firstChild(root(document), 'extLst')).find(node =>
    node.name.localName === 'dataModelExt' && node.name.namespaceUri === drawingNamespace);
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
    const internalDrawing = slot === 'drawing' && parts.drawing.ownerSlot === 'data';
    const ownerPart = internalDrawing ? parts.data.partPath : owner;
    const id = internalDrawing ? parts.drawing.relation.id : allocateRelationshipId(relations);
    const relation = { id, type: parts[slot].relation.type || profile.documentRelationships + '/' + suffix,
      target: relativeTarget(ownerPart, destination), targetMode: 'Internal' };
    if (internalDrawing) updateOoxmlRelationships(context.entries, ownerPart, { upsert: [relation] });
    else {
      copied.push(relation);
      relations.push(relation);
    }
    parts[slot].partPath = destination;
    if (slot === 'data') {
      const link = firstDescendant(frame, 'relIds');
      setOoxmlAttribute(link, ooxmlName('r', 'dm', profile.relationshipAttributes), id);
    } else {
      const extension = drawingExtension(parts.data.document);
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


export function writePptxDiagramSplit(entries, edit) {
  const context = slideEditContext(entries, edit.slideId);
  const frame = requiredShape(context.slideRoot, edit.shapeId);
  const group = cloneOoxmlNode(edit.syntax);
  const parent = findParent(context.slideRoot, frame);
  const authored = firstDescendant(frame, 'cNvPr');
  const staged = firstDescendant(group, 'cNvPr');
  if (!parent || !authored || !staged) throw new Error('PPTX diagram shape tree is missing');
  Object.assign(staged, cloneOoxmlNode(authored));
  const { added } = rebasePptxDiagramSplitRelationships(group, edit.relationships, context.slide.relationships, context.slide.partPath);
  if (added.length) updateOoxmlRelationships(entries, context.slide.partPath, { upsert: added });
  parent.children.splice(parent.children.indexOf(frame), 1, group);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}
