import type { SlideEditContext } from '../presentation/editorXmlSupport.js';
import type { OoxmlArchiveEntries, OoxmlRelationshipMutation, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import { posix as path } from 'node:path';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { diagramSource, diagramDrawingExtension, isDiagram, partDefinition, relationshipAttribute } from '../presentation/diagramParts.js';
import { inspectPptxPackage, pptxRelationshipsFor } from '../presentation/package.js';
import { rebasePptxDiagramSplitRelationships } from '../presentation/diagramSplit.js';
import { pptxDiagramCreationSlots } from '../ast/diagramCreation.js';
import { writePptxContentDrawing } from './placeholderContent.js';
import { writePptxDeletedShape } from './deletedShape.js';
import { allocatePart, allocateRelationshipId, allDescendants, firstDescendant, relativeTarget,
  findParent, referencedPptxRelationshipIds, requiredShape, root, slideEditContext } from '../presentation/editorXmlSupport.js';

export function writePptxDiagramCreation(entries: Map<string, Uint8Array>, edit: Record<string, any>) {
  const context = slideEditContext(entries,edit.slideId);
  const { profile } = context.inspection;
  const source = requiredShape(context.slideRoot,edit.shapeId);
  const parent = findParent(context.slideRoot,source);
  if (parent?.name.localName !== 'spTree') throw new Error('SmartArt conversion requires native top-level shape syntax');
  const graphic = cloneOoxmlNode(edit.syntax);
  const identity = cloneOoxmlNode(firstDescendant(source,'cNvPr')!);
  const slot = firstDescendant(graphic,'cNvPr');
  if (!identity || !slot) throw new Error('PPTX SmartArt source drawing has no identity');
  for (const name of ['id','name','title','descr']) setOoxmlAttribute(identity,ooxmlName('',name,''),edit.identity[name]);
  Object.assign(slot,identity);
  const existingParts = new Set([...entries.keys()].map(path=>path.toLowerCase()));
  const overrides: Record<string, any> = {};
  const relations = [];
  const ids = new Set(context.slide.relationships.map((link)=>link.id));
  const anchor = firstDescendant(graphic,'relIds');
  const markers = {data:'dm',layout:'lo',quickStyle:'qs',colors:'cs'};
  for (const [key,part] of Object.entries(edit.markup)) {
    const format = pptxDiagramCreationSlots[key as keyof typeof pptxDiagramCreationSlots];
    if (existingParts.has((part as Record<string, any>).partPath.toLowerCase())) throw new Error('PPTX diagram part already exists: ' + (part as Record<string, any>).partPath);
    existingParts.add((part as Record<string, any>).partPath.toLowerCase());
    overrides[(part as Record<string, any>).partPath] = format.contentType;
    writeArchiveText(entries,(part as Record<string, any>).partPath,serializeOoxmlXml((part as Record<string, any>).syntax));
    if (!markers[key as keyof typeof markers]) continue;
    const base = edit.relationshipIds[key];
    let id = base;
    for (let index=1; ids.has(id); index++) id = base + '_' + index;
    ids.add(id);
    setOoxmlAttribute(anchor!,ooxmlName('r',markers[key as keyof typeof markers],profile.relationshipAttributes),id);
    relations.push({id,type:profile.documentRelationships+'/'+format.type,
      target:relativeTarget(context.slide.partPath,(part as Record<string, any>).partPath),targetMode:'Internal'});
  }
  for (const part of Object.values(edit.markup)) {
    if (!(part as Record<string, any>).relationships.length) continue;
    const upsert=(part as Record<string, any>).relationships.map((relation: Record<string, any>)=>{
      if (relation.targetMode === 'External') return relation;
      if (!entries.has(relation.resolvedTarget)) throw new Error('PPTX diagram picture dependency was not materialized: ' + relation.resolvedTarget);
      return {...relation,target:relativeTarget((part as Record<string, any>).partPath,relation.resolvedTarget)};
    });
    updateOoxmlRelationships(entries,(part as Record<string, any>).partPath,{upsert});
  }
  updateOoxmlContentTypes(entries,{overrides});
  updateOoxmlRelationships(entries,context.slide.partPath,{upsert:relations as readonly OoxmlRelationshipMutation[] | undefined});
  const retired = new Set(referencedPptxRelationshipIds(source));
  if (edit.placeholder) writePptxContentDrawing(parent,graphic,edit.placeholder);
  else parent.children.splice(parent.children.indexOf(source),1,graphic);
  writeArchiveText(entries,context.slide.partPath,serializeOoxmlXml(context.slideDocument));
  for (const shapeId of edit.sourceIds.slice(1)) {
    for (const id of writePptxDeletedShape(entries,{slideId:edit.slideId,shapeId,removedShapeIds:[shapeId]})) retired.add(id);
  }
  return retired;
}

export function writePptxDiagram(entries: Map<string, Uint8Array>, slideId: string, shapeId: string, markup: Record<string, any>, slots: readonly string[], assets?: Readonly<Record<string, import('../ast/pictureFills.js').PictureFillAsset>>, active?: readonly string[]) {
  const context = slideEditContext(entries, slideId);
  const frame = requiredShape(context.slideRoot, shapeId);
  const parts = diagramSource(firstDescendant(frame, 'graphicData'), {
    ...context, packageModel: context.inspection.packageModel,
    relationshipMap: new Map(context.slide.relationships.map((relation) => [relation.id, relation])),
  });
  if (!parts?.drawing || !parts.data) throw new Error('PPTX diagram source or drawing is unavailable at save');
  const desired = new Set(slots);
  for (const slot of desired) {
    if (!parts[slot] || !markup[slot]) throw new Error('PPTX diagram part is unavailable at save: ' + slot);
    parts[slot].document = cloneOoxmlNode(markup[slot].syntax);
  }
  const drawingRelationId = parts.drawing.relation.id;
  const current = preserveDiagramSiblings(context, frame, parts, markup);
  preserveAppearanceSiblings(context, frame, parts, slots, current, markup);
  if (parts.drawing.partPath !== parts.drawing.relation.resolvedTarget) for (const slot of ['data', 'drawing']) desired.add(slot);
  else {
    // The authored source can move during a snapshot copy. Keep the current owner-local cache ID.
    const extension = diagramDrawingExtension(root(parts.data.document));
    if (extension) setOoxmlAttribute(extension, ooxmlName('', 'relId', ''), drawingRelationId);
  }
  for (const slot of desired) {
    const part = parts[slot]!;
    writeArchiveText(entries, part.partPath, serializeOoxmlXml(part.document));
  }
  for (const slot of ['data','drawing']) {
    const staged=markup[slot];
    if(!staged?.retiredImageIds) continue;
    const owner=parts[slot]!.partPath;
    const upsert=[], overrides: Record<string, any>={};
    const before=inspectPptxPackage(entries);
    const links=pptxRelationshipsFor(before.packageModel,owner);
    for (const relation of staged.relationships) {
      const target=relation.resolvedTarget;
      const asset=assets?.[target];
      if(!asset || !relation.type.endsWith('/image')) continue;
      const bytes=Buffer.from(asset.dataBase64,'base64');
      if(entries.has(target) && !bytes.equals(entries.get(target)!)) throw new Error('Diagram picture path is occupied');
      entries.set(target,bytes);
      overrides[target]=asset.mimeType;
      upsert.push({...relation,target:relativeTarget(owner,target)});
    }
    const removeIds=staged.retiredImageIds;
    updateOoxmlRelationships(entries,owner,{removeIds,upsert});
    for (const link of links) {
      if(!removeIds.includes(link.id) || !link.type.endsWith('/image') || link.targetMode!=='Internal') continue;
      const path=link.resolvedTarget;
      if (active?.includes(path) || before.packageModel.relationshipSets.some(set=>set.relationships.some(other=>
          other.resolvedTarget===path && (set.sourcePart!==owner || !removeIds.includes(other.id))))) continue;
      entries.delete(path);
      overrides[path]=null;
    }
    updateOoxmlContentTypes(entries,{overrides});
  }
}


function diagramDestination(entries: OoxmlArchiveEntries, source: string, slot: string | undefined, scheduled: string) {
  if (source === scheduled) return allocatePart(entries,path.dirname(source),slot!,'.xml');
  if (path.dirname(source)!==path.dirname(scheduled) || entries.has(scheduled)
    || !new RegExp('^'+slot+'[1-9][0-9]*[.]xml$','u').test(path.basename(scheduled))) {
    throw new Error('PPTX diagram copy target conflicts with the active document');
  }
  return scheduled;
}

function copyPart(context: SlideEditContext, source: string, destination: string) {
  const bytes = context.entries.get(source);
  if (!bytes) throw new Error('Missing PPTX diagram part: ' + source);
  context.entries.set(destination, bytes);
}

function preserveDiagramSiblings(context: SlideEditContext, frame: OoxmlXmlElement, parts: Record<string, any>, markup: Record<string, any>) {
  const packageModel = context.inspection.packageModel;
  const associations = packageModel.relationshipSets.flatMap((set) => set.relationships);
  const frameReferences = allDescendants(context.slideRoot).filter(node => isDiagram(node) && node.name.localName === 'relIds'
    && relationshipAttribute(node, 'dm') === parts.data.relation.id);
  const shared = [parts.data, parts.drawing].some(part => associations.filter((relation) =>
    relation.targetMode === 'Internal' && relation.resolvedTarget === part.partPath).length > 1);
  const planned = markup.data.partPath!==parts.data.partPath || markup.drawing.partPath!==parts.drawing.partPath;
  if (!planned && !shared && frameReferences.length < 2) return [...context.slide.relationships];

  const owner = context.slide.partPath;
  const relations: OoxmlRelationshipMutation[] = [...context.slide.relationships];
  const profile = context.inspection.profile;
  const copied = [];
  const overrides: Record<string, any> = {};
  for (const [slot, suffix] of [['data', 'diagramData'], ['drawing', 'diagramDrawing']]) {
    const source = parts[slot!].partPath;
    const destination = diagramDestination(context.entries,source,slot,markup[slot!].partPath);
    // Reserve the part while allocating the next path and preserve the original file.
    copyPart(context, source, destination);
    const nested = pptxRelationshipsFor(packageModel, source).filter(relation =>
      slot !== 'data' || !relation.type.endsWith('/diagramDrawing')).map(relation => relation.targetMode === 'External'
      ? relation : { ...relation, target: relativeTarget(destination, relation.resolvedTarget) });
    if (nested.length) updateOoxmlRelationships(context.entries, destination, { upsert: nested });
    overrides[destination] = ooxmlContentTypeForPart(packageModel.contentTypes, source);
    const internalDrawing = slot === 'drawing' && parts.drawing.ownerSlot === 'data';
    const ownerPart = internalDrawing ? parts.data.partPath : owner;
    const id = internalDrawing ? parts.drawing.relation.id : allocateRelationshipId(relations);
    const relation: OoxmlRelationshipMutation = { id, type: parts[slot!].relation.type || profile.documentRelationships + '/' + suffix,
      target: relativeTarget(ownerPart, destination), targetMode: 'Internal' };
    if (internalDrawing) updateOoxmlRelationships(context.entries, ownerPart, { upsert: [relation] });
    else {
      copied.push(relation);
      relations.push(relation);
    }
    parts[slot!].partPath = destination;
    if (slot === 'data') {
      const link = firstDescendant(frame, 'relIds');
      setOoxmlAttribute(link!, ooxmlName('r', 'dm', profile.relationshipAttributes), id);
    } else {
      const extension = diagramDrawingExtension(root(parts.data.document));
      setOoxmlAttribute(extension!, ooxmlName('', 'relId', ''), id);
    }
  }
  updateOoxmlContentTypes(context.entries, { overrides });
  updateOoxmlRelationships(context.entries, owner, { upsert: copied as readonly OoxmlRelationshipMutation[] | undefined });
  writeArchiveText(context.entries, owner, serializeOoxmlXml(context.slideDocument));
  return relations;
}

function preserveAppearanceSiblings(context: SlideEditContext, frame: OoxmlXmlElement, parts: Record<string, any>, slots: readonly string[], relations: any[], markup: Record<string, any>) {
  const owner = context.slide.partPath;
  const profile = context.inspection.profile;
  const packageModel = context.inspection.packageModel;
  const associations = packageModel.relationshipSets.flatMap((set) => set.relationships);
  const links = allDescendants(context.slideRoot).filter(node => isDiagram(node) && node.name.localName === 'relIds');
  const selected = firstDescendant(frame, 'relIds');
  const copied = [];
  const overrides: Record<string, any> = {};
  for (const slot of slots.filter(slot => slot !== 'data' && slot !== 'drawing')) {
    const part = parts[slot];
    if (slot !== 'colors' && slot !== 'quickStyle' && slot !== 'layout') throw new Error('Unsupported PPTX diagram part');
    const [key] = partDefinition[slot];
    const shared = associations.filter((relation) => relation.targetMode === 'Internal' && relation.resolvedTarget === part.partPath).length > 1
      || links.filter(link => relationshipAttribute(link, key) === part.relation.id).length > 1;
    if (!shared && markup[slot].partPath === part.partPath) continue;
    const source = part.partPath;
    const target = diagramDestination(context.entries,source,slot,markup[slot].partPath);
    const id = allocateRelationshipId(relations);
    const relation = { id, type: part.relation.type, target: relativeTarget(owner, target), targetMode: 'Internal' };
    copyPart(context, source, target);
    const dependencies = pptxRelationshipsFor(packageModel, source).map(dependency => dependency.targetMode === 'External'
      ? dependency : { ...dependency, target: relativeTarget(target, dependency.resolvedTarget) });
    if (dependencies.length) updateOoxmlRelationships(context.entries, target, { upsert: dependencies });
    overrides[target] = ooxmlContentTypeForPart(packageModel.contentTypes, source);
    copied.push(relation);
    relations.push(relation);
    part.partPath = target;
    setOoxmlAttribute(selected!, ooxmlName('r', key, profile.relationshipAttributes), id);
  }
  if (!copied.length) return;
  updateOoxmlContentTypes(context.entries, { overrides });
  updateOoxmlRelationships(context.entries, owner, { upsert: copied as readonly OoxmlRelationshipMutation[] | undefined });
  writeArchiveText(context.entries, owner, serializeOoxmlXml(context.slideDocument));
}


export function writePptxDiagramSplit(entries: Map<string, Uint8Array>, edit: Record<string, any>) {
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
