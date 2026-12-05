// @ts-nocheck
import { posix as path } from 'node:path';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { writeArchiveText, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allocateRelationshipId, allDescendants, allShapeNodes, attribute, elementChildren, findParent, firstChild, firstDescendant,
  relativeTarget, relationshipPart, removeNode, requiredShape, slideEditContext,
} from '../presentation/editorXmlSupport.js';
import { applyPptxShapeTransformEdit } from '../presentation/editorTextTransition.js';
import { applyGroupTransformToChild } from '../presentation/shapeGrouping.js';
import { pptxRelationshipsFor } from '../presentation/package.js';
import { validatePptxPackageForSave } from '../presentation/validation.js';
import { parsePptxPresentationAst } from '../parser/presentation.js';
import { captureSelectedTiming } from '../ast/shapeClipboardTiming.js';
import { prepareShapeFormat } from '../ast/shapeFormatPainter.js';

import { decodePptxShapeClipboard, pptxShapeClipboardLimits, pptxShapeClipboardManifestPath as manifestPath } from '../parser/shapeClipboard.js';

const { maxArchiveBytes, maxContentBytes, maxParts } = pptxShapeClipboardLimits;
const contentTypes = '[Content_Types].xml';
const shapeKinds = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp']);
const sourceOnlyParts = /\.(?:presentation(?:\.main)?|slideLayout|slideMaster|notesSlide|notesMaster|handoutMaster|comments|commentAuthors)\+xml$/u;
const relationTarget = relationship => relationship.resolvedTarget.split(/[?#]/u, 1)[0];
const localAttribute = name => ooxmlName('', name, '');
const partsComparisonKey = part => decodeURIComponent(part).normalize('NFC').toLowerCase();

function shapeIdentity(node) {
  return attribute(firstDescendant(node, 'cNvPr'), 'id');
}

function identityNodes(node) {
  return allDescendants(node).filter(item => item.name.localName === 'cNvPr'
    && item.name.namespaceUri.includes('/presentationml/'));
}

function copyNamespaces(copy, ancestors) {
  for (const ancestor of ancestors) {
    for (const { name, value } of ancestor.attributes.filter(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns)) {
      if (!copy.attributes.some(item => item.name.namespaceUri === name.namespaceUri && item.name.localName === name.localName)) {
        setOoxmlAttribute(copy, name, value);
      }
    }
  }
}

function pruneShapeLinks(node, ids) {
  for (const connection of allDescendants(node).filter(item => ['stCxn', 'endCxn'].includes(item.name.localName))) {
    const destination = ids.get(attribute(connection, 'id'));
    if (destination) setOoxmlAttribute(connection, localAttribute('id'), destination);
    else removeNode(findParent(node, connection), connection);
  }
}

function partTypes(model, part) {
  return ooxmlContentTypeForPart(model.contentTypes, part);
}

function directShapes(tree, namespace) {
  return elementChildren(tree).filter(({ name }) => name.namespaceUri === namespace && shapeKinds.has(name.localName));
}

function remapRelationshipAttributes(node, namespace, remap) {
  for (const item of [node, ...allDescendants(node)]) {
    const incoming = item.attributes.filter(({ name }) => name.namespaceUri === namespace);
    for (const { name, value } of incoming) {
      const target = remap.get(value);
      if (!target && ['hlinkClick', 'hlinkHover'].includes(item.name.localName)) {
        if (item !== node) removeNode(findParent(node, item), item);
        break;
      }
      if (!target) throw new Error('PPTX clipboard drawing refers to an unavailable relationship: ' + value);
      setOoxmlAttribute(item, name, target);
    }
  }
}

function usedRelationships(nodes, relationshipNamespace) {
  const found = new Set();
  const read = element => {
    for (const { name, value } of element.attributes) {
      if (name.namespaceUri === relationshipNamespace) found.add(value);
    }
  };
  for (const node of nodes) { read(node); visitOoxmlElements(node, read) }
  return found;
}

function trackParts(entries, model, primary, reserve) {
  const queue = new Set();
  function add(part) {
    if (queue.has(part)) return;
    if (queue.size >= maxParts - 5 || !entries.has(part) || !partTypes(model, part) || sourceOnlyParts.test(partTypes(model, part))) {
      throw new Error('PPTX clipboard cannot include the referenced part: ' + part);
    }
    queue.add(part);
    reserve(part);
  }
  for (const part of primary) add(part);
  for (const part of queue) {
    for (const relationship of pptxRelationshipsFor(model, part)) {
      if (relationship.targetMode === 'Internal') add(relationTarget(relationship));
    }
  }
  return queue;
}

export function capturePptxShapes(entries, ast, request) {
  const slide = ast.presentation.slides.find(item => item.id === request.slideId);
  const shapeIds = request.shapeIds;
  if (!slide || !Array.isArray(shapeIds) || !shapeIds.length || shapeIds.length > 500
      || shapeIds.some(id => typeof id !== 'string') || new Set(shapeIds).size !== shapeIds.length) {
    throw new TypeError('PPTX object copy requires a slide and selected identities');
  }
  let editableEntries = entries;
  const requested = new Set(shapeIds);
  function includeInheritedTransform(shapes) {
    for (const shape of shapes) {
      if (requested.has(shape.id) && !shape.transformExplicit && shape.bounds.width > 0 && shape.bounds.height > 0) {
        if (editableEntries === entries) editableEntries = new Map(entries);
        applyPptxShapeTransformEdit(editableEntries, {
          kind: 'presentation.setShapeTransform', slideId: slide.id, shapeId: shape.id,
          bounds: shape.bounds, rotation: shape.rotation, flipHorizontal: shape.flipHorizontal, flipVertical: shape.flipVertical,
        }, { validateLocks: false });
      }
      includeInheritedTransform(shape.children ?? []);
    }
  }
  includeInheritedTransform(slide.elements);
  const context = slideEditContext(editableEntries, request.slideId);
  const { profile, packageModel, parts } = context.inspection;
  const { slideRoot, slideDocument } = context;
  const slidePart = context.slide.partPath;
  const common = firstChild(slideRoot, 'cSld');
  const tree = firstChild(common, 'spTree');
  const available = allShapeNodes(slideRoot);
  if (shapeIds.some(id => !available.some(shape => shapeIdentity(shape) === id))) {
    throw new Error('PPTX clipboard selection no longer contains every selected drawing');
  }
  const copied = [];
  for (const node of available) {
    if (!requested.has(shapeIdentity(node))) continue;
    const ancestors = [];
    let parent = findParent(slideRoot, node);
    while (parent && parent !== slideRoot) {
      ancestors.push(parent);
      parent = findParent(slideRoot, parent);
    }
    if (ancestors.some(item => item.name.localName === 'grpSp' && requested.has(shapeIdentity(item)))) continue;
    const copy = cloneOoxmlNode(node);
    copyNamespaces(copy, [...ancestors, slideRoot]);
    for (const group of ancestors.filter(item => item.name.localName === 'grpSp')) applyGroupTransformToChild(group, copy);
    const placeholder = firstDescendant(firstChild(firstChild(copy, 'nvSpPr'), 'nvPr'), 'ph');
    if (placeholder) removeNode(findParent(copy, placeholder), placeholder);
    copied.push(copy);
  }
  const retained = new Map(copied.flatMap(shape => identityNodes(shape).map(node => {
    const id = attribute(node, 'id');
    return [id, id];
  })));
  for (const shape of copied) pruneShapeLinks(shape, retained);
  const timing = request.includeTiming === false ? undefined : captureSelectedTiming(firstChild(slideRoot, 'timing'), retained);
  if (timing) copyNamespaces(timing, [slideRoot]);
  const originalSlideParts = new Set(parts.slides.map(item => item.partPath));
  const relationshipIds = usedRelationships(timing ? [...copied, timing] : copied, profile.relationshipAttributes);
  const relationships = context.slide.relationships.filter(({ id }) => relationshipIds.has(id));
  if (relationships.length !== relationshipIds.size) throw new Error('PPTX clipboard drawing references a missing source relationship');
  tree.children = elementChildren(tree).filter(({ name }) => ['nvGrpSpPr', 'grpSpPr'].includes(name.localName)).concat(copied);
  common.children = [tree];
  slideRoot.children = timing ? [common, timing] : [common];
  const fragment = new Map();
  writeArchiveText(fragment, contentTypes, '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  writeArchiveText(fragment, manifestPath, JSON.stringify({ version: 1, conformance: profile.conformance, slidePart }));
  writeArchiveText(fragment, slidePart, serializeOoxmlXml(slideDocument));
  const overrides = { [manifestPath]: 'application/json', [slidePart]: partTypes(packageModel, slidePart) };
  let contentBytes = [...fragment.values()].reduce((sum, bytes) => sum + bytes.byteLength, 0);
  const resources = trackParts(editableEntries, packageModel, relationships.filter(value =>
    value.targetMode === 'Internal' && !originalSlideParts.has(relationTarget(value))).map(relationTarget), part => {
    const bytes = editableEntries.get(part);
    contentBytes += bytes.byteLength;
    if (contentBytes > maxContentBytes) throw new Error('PPTX copied object data is too large');
    fragment.set(part, bytes);
    overrides[part] = partTypes(packageModel, part);
  });
  updateOoxmlContentTypes(fragment, { overrides });
  if (relationships.length) updateOoxmlRelationships(fragment, slidePart, { upsert: relationships });
  for (const resource of resources) {
    const relations = pptxRelationshipsFor(packageModel, resource);
    if (relations.length) updateOoxmlRelationships(fragment, resource, { upsert: relations });
  }
  const bytes = writeOoxmlArchive(fragment);
  if (bytes.byteLength > maxArchiveBytes) throw new Error('PPTX copied object data is too large');
  return { dataBase64: Buffer.from(bytes).toString('base64'), count: copied.length, hasTiming: !!timing };
}

export function paintPptxShapeFormat(entries, ast, command) {
  const { fragment, manifest, sourceModel, source } = decodePptxShapeClipboard(command.dataBase64);
  const nextEntries = new Map(entries);
  const context = slideEditContext(nextEntries, command.slideId);
  const { profile, parts } = context.inspection;
  const destModel = context.inspection.packageModel;
  const destPart = context.slide.partPath;
  if (manifest.conformance !== profile.conformance || source.name.namespaceUri !== profile.presentationml) {
    throw new Error('PPTX object copy requires matching Strict or Transitional packages');
  }
  const sourceCommon = firstChild(source, 'cSld');
  const sourceTree = firstChild(sourceCommon, 'spTree');
  const [sourceShape, ...others] = directShapes(sourceTree, profile.presentationml);
  if (!sourceShape || others.length) throw new Error('PPTX painting requires exactly one source object');
  const targetShape = requiredShape(context.slideRoot, command.shapeId);
  copyNamespaces(sourceShape, [sourceTree, sourceCommon, source]);
  const format = prepareShapeFormat(sourceShape, targetShape, profile, copyNamespaces);
  const usedParts = new Set([...entries.keys()].map(partsComparisonKey));
  const assigned = new Map();
  const counters = new Map();
  const overrides = {};
  function assign(part) {
    if (part === manifestPath || part === manifest.slidePart) throw new Error('PPTX clipboard relationship points to fragment metadata');
    const extension = path.extname(part);
    const stem = path.join(path.dirname(part), path.basename(part, extension)) + '-paste';
    let index = counters.get(stem) ?? 1;
    let target;
    do { target = stem + index++ + extension } while (usedParts.has(partsComparisonKey(target)) || usedParts.has(partsComparisonKey(relationshipPart(target))));
    counters.set(stem, index);
    usedParts.add(partsComparisonKey(target));
    usedParts.add(partsComparisonKey(relationshipPart(target)));
    assigned.set(part, target);
    nextEntries.set(target, fragment.get(part));
    overrides[target] = partTypes(sourceModel, part);
  }
  const sourceRelationships = pptxRelationshipsFor(sourceModel, manifest.slidePart);
  const selectedReferences = usedRelationships(format.nodes, profile.relationshipAttributes);
  const relationships = sourceRelationships.filter(relation => selectedReferences.has(relation.id));
  const isInternalSlide = relation => relation.targetMode === 'Internal' && relation.type === profile.documentRelationships + '/slide';
  const copiedParts = trackParts(fragment, sourceModel, relationships.filter(value => value.targetMode === 'Internal'
    && !isInternalSlide(value)).map(relationTarget), assign);
  function remapDependency(relation, owner) {
    if (relation.targetMode === 'External') return relation;
    const part = relationTarget(relation);
    const target = assigned.get(part);
    if (!target) throw new Error('PPTX clipboard resource graph is incomplete');
    return { ...relation, target: relativeTarget(owner, target) + relation.resolvedTarget.slice(part.length) };
  }
  for (const part of copiedParts) {
    const target = assigned.get(part);
    const relations = pptxRelationshipsFor(sourceModel, part).map(item => remapDependency(item, target));
    if (relations.length) updateOoxmlRelationships(nextEntries, target, { upsert: relations });
  }
  const relationMap = new Map();
  const destination = [...pptxRelationshipsFor(destModel, destPart)];
  const inserted = [];
  for (const relation of relationships) {
    let mapped;
    if (isInternalSlide(relation)) {
      const previous = relationTarget(relation);
      if (previous === manifest.slidePart) mapped = { ...relation, target: relativeTarget(destPart, destPart) };
      else if (command.sameDocument === true && parts.slides.some(slide => slide.partPath === previous)) {
        mapped = { ...relation, target: relativeTarget(destPart, previous) + relation.resolvedTarget.slice(previous.length) };
      } else continue;
    } else mapped = remapDependency(relation, destPart);
    const id = allocateRelationshipId(destination);
    const next = { ...mapped, id };
    destination.push(next);
    inserted.push(next);
    relationMap.set(relation.id, id);
  }
  for (const node of format.nodes) remapRelationshipAttributes(node, profile.relationshipAttributes, relationMap);
  format.apply();
  updateOoxmlContentTypes(nextEntries, { overrides });
  if (inserted.length) updateOoxmlRelationships(nextEntries, destPart, { upsert: inserted });
  writeArchiveText(nextEntries, destPart, serializeOoxmlXml(context.slideDocument));
  validatePptxPackageForSave(nextEntries);
  const updated = parsePptxPresentationAst(nextEntries);
  const meta = createNodeMeta({ ...updated.meta, dirtyState: 'modified' });
  const slideNodeId = 'pptx:slide:' + command.slideId;
  const structuralChanges = [Object.freeze({
    kind: 'property', nodeId: 'pptx:shape:' + command.slideId + ':' + shapeIdentity(targetShape), property: 'format',
  })];
  const changedNodeIds = Object.freeze([slideNodeId, ...structuralChanges.map(change => change.nodeId)]);
  return {
    entries: nextEntries,
    ast: Object.freeze({ ...updated, meta, dirtyNodeIds: changedNodeIds, presentation: Object.freeze({ ...updated.presentation, meta }) }),
    result: Object.freeze({
      changed: true, changedNodeIds, structuralChanges: Object.freeze(structuralChanges),
      changedParts: Object.freeze([...nextEntries].flatMap(([part, value]) => value === entries.get(part) ? [] : [part])),
      inverse: Object.freeze({ kind: 'pptx.internal.restore', commandKind: command.kind }),
    }),
  };
}

export { copyNamespaces, directShapes, identityNodes, partTypes, partsComparisonKey, pruneShapeLinks,
  relationTarget, remapRelationshipAttributes, trackParts, usedRelationships };
