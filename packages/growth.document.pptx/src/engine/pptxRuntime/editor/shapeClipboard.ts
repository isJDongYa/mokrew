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
import { omitUndefined, itemAt, isList } from '@mokrew/contracts/field-values';
import type { PresentationDrawing, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlElement, OoxmlPackageRelationship } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText, writeOoxmlArchive } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { processMarkupCompatibility } from '@mokrew/document/opc/ooxml/mce';
import { OOXML_NAMESPACE, SUPPORTED_PPTX_NAMESPACES } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { cloneOoxmlNode, ooxmlName, serializeOoxmlXml, setOoxmlAttribute, visitOoxmlElements } from '@mokrew/document/opc/ooxml/xmlAst';
import {
  allDescendants, allShapeNodes, attribute, elementChildren, findParent, firstChild, firstDescendant,
  removeNode, slideEditContext,
} from '../presentation/editorXmlSupport.js';
import { applyPptxShapeTransformEdit } from '../presentation/editorTextTransition.js';
import { applyGroupTransformToChild } from '../presentation/shapeGrouping.js';
import { pptxRelationshipsFor } from '../presentation/package.js';
import { capturePptxShapeFormat, pptxDrawingFormatProperties } from '../ast/shapeFormatPainter.js';
import { captureSelectedTiming } from '../ast/shapeClipboardTiming.js';

import { pptxShapeClipboardLimits, pptxShapeClipboardManifestPath as manifestPath } from '../parser/shapeClipboard.js';

const { maxArchiveBytes, maxContentBytes, maxParts } = pptxShapeClipboardLimits;
const contentTypes = '[Content_Types].xml';
const shapeKinds = new Set(['sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp']);
const sourceOnlyParts = /\.(?:presentation(?:\.main)?|slideLayout|slideMaster|notesSlide|notesMaster|handoutMaster|comments|commentAuthors)\+xml$/u;
const relationTarget = (relationship: OoxmlPackageRelationship) => relationship.resolvedTarget.split(/[?#]/u, 1)[0] ?? '';
const localAttribute = (name: string) => ooxmlName('', name, '');
const partsComparisonKey = (part: string) => decodeURIComponent(part).normalize('NFC').toLowerCase();

function shapeIdentity(node: OoxmlXmlElement) {
  return attribute(firstDescendant(node, 'cNvPr'), 'id');
}

function identityNodes(node: OoxmlXmlElement | undefined) {
  return allDescendants(node).filter(item => item.name.localName === 'cNvPr'
    && item.name.namespaceUri.includes('/presentationml/'));
}

function copyNamespaces(copy: OoxmlXmlElement, ancestors: OoxmlXmlElement[]) {
  for (const ancestor of ancestors) {
    for (const { name, value } of ancestor.attributes.filter(item => item.name.namespaceUri === OOXML_NAMESPACE.xmlns)) {
      if (!copy.attributes.some(item => item.name.namespaceUri === name.namespaceUri && item.name.localName === name.localName)) {
        setOoxmlAttribute(copy, name, value);
      }
    }
  }
}

function pruneShapeLinks(node: OoxmlXmlElement, ids: ReadonlyMap<string, string>) {
  let detachedEndpoints = 0;
  for (const connection of allDescendants(node).filter(item => ['stCxn', 'endCxn'].includes(item.name.localName))) {
    const destination = ids.get(attribute(connection, 'id') ?? '');
    if (destination) setOoxmlAttribute(connection, localAttribute('id'), destination);
    else {
      removeNode(findParent(node, connection), connection);
      detachedEndpoints++;
    }
  }
  return detachedEndpoints;
}

function partTypes(model: Parameters<typeof pptxRelationshipsFor>[0], part: string) {
  return ooxmlContentTypeForPart(model.contentTypes, part);
}

function directShapes(tree: OoxmlXmlElement | undefined, namespace: string) {
  return elementChildren(tree).filter(({ name }) => name.namespaceUri === namespace && shapeKinds.has(name.localName));
}

function remapRelationshipAttributes(node: OoxmlXmlElement, namespace: string, remap: ReadonlyMap<string, string>) {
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

function usedRelationships(nodes: readonly OoxmlXmlElement[], relationshipNamespace: string) {
  const found = new Set<string>();
  const read = (element: OoxmlXmlElement) => {
    for (const { name, value } of element.attributes) {
      if (name.namespaceUri === relationshipNamespace) found.add(value);
    }
  };
  for (const node of nodes) { read(node); visitOoxmlElements(node, read) }
  return found;
}

function trackParts(entries: OoxmlArchiveEntries, model: Parameters<typeof pptxRelationshipsFor>[0], primary: Iterable<string, void, void>, reserve: (part: string) => void) {
  const queue = new Set<string>();
  function add(part: string) {
    if (queue.has(part)) return;
    if (queue.size >= maxParts - 5 || !entries.has(part) || !partTypes(model, part) || sourceOnlyParts.test(partTypes(model, part) ?? '')) {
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

export function capturePptxShapes(entries: OoxmlArchiveEntries, ast: PresentationSnapshot, request: { slideId?: string; shapeIds?: readonly string[]; native?: boolean; purpose?: string; includeTiming?: boolean }, preserveParents = false) {
  const slide = ast.presentation.slides.find((item: PresentationSlide) => item.id === request.slideId);
  const shapeIds = request.shapeIds;
  if (!slide || !isList(shapeIds) || !shapeIds.length || shapeIds.length > 500
      || shapeIds.some(id => typeof id !== 'string') || new Set(shapeIds).size !== shapeIds.length) {
    throw new TypeError('PPTX object copy requires a slide and selected identities');
  }
  let changedEntries: Map<string, Uint8Array> | undefined;
  const slideId = slide.id;
  const requested = new Set(shapeIds);
  function includeInheritedTransform(shapes: readonly PresentationDrawing[]) {
    for (const shape of shapes) {
      if (requested.has(shape.id) && !shape.transformExplicit && shape.bounds.width > 0 && shape.bounds.height > 0) {
        changedEntries ??= new Map(entries);
        applyPptxShapeTransformEdit(changedEntries, omitUndefined({
          kind: 'presentation.setShapeTransform', slideId, shapeId: shape.id,
          bounds: shape.bounds, rotation: shape.rotation, flipHorizontal: shape.flipHorizontal, flipVertical: shape.flipVertical,
        }), { validateLocks: false });
      }
      includeInheritedTransform(shape.children ?? []);
    }
  }
  includeInheritedTransform(slide.elements);
  const editableEntries = changedEntries ?? entries;
  const context = slideEditContext(editableEntries, slideId);
  const { profile, packageModel, parts } = context.inspection;
  const { slideRoot, slideDocument } = context;
  const slidePart = context.slide.partPath;
  const common = firstChild(slideRoot, 'cSld');
  const tree = firstChild(common, 'spTree');
  if (!tree || !common) throw new Error('PPTX clipboard source has no drawing tree');
  // Inactive AlternateContent branches may repeat the same cNvPr id.
  // Keep the native drawing for the branch that owns the selected AST node.
  const active = new WeakSet<OoxmlXmlElement>();
  processMarkupCompatibility({ kind: 'document', children: [slideRoot] }, SUPPORTED_PPTX_NAMESPACES, {
    ignorePreservation: true, onElement(source) { active.add(source); },
  });
  const available = allShapeNodes(slideRoot).filter(shape => active.has(shape));
  if (shapeIds.some(id => !available.some(shape => shapeIdentity(shape) === id))) {
    throw new Error('PPTX clipboard selection no longer contains every selected drawing');
  }
  const copied: OoxmlXmlElement[] = [];
  for (const node of available) {
    const id = shapeIdentity(node);
    if (!id || !requested.has(id)) continue;
    const ancestors: OoxmlXmlElement[] = [];
    let parent = findParent(slideRoot, node);
    while (parent && parent !== slideRoot) {
      ancestors.push(parent);
      parent = findParent(slideRoot, parent);
    }
    if (ancestors.some(item => item.name.localName === 'grpSp' && requested.has(shapeIdentity(item) ?? ''))) continue;
    const copy = cloneOoxmlNode(node);
    copyNamespaces(copy, [...ancestors, slideRoot]);
    if (!preserveParents) {
      for (const group of ancestors.filter(item => item.name.localName === 'grpSp')) applyGroupTransformToChild(group, copy);
    }
    const placeholder = firstDescendant(firstChild(firstChild(copy, 'nvSpPr'), 'nvPr'), 'ph');
    if (placeholder) removeNode(findParent(copy, placeholder), placeholder);
    copied.push(copy);
  }
  // A brush never needs the source object's text, embedded file or image.
  if (request.native && request.purpose === 'format') {
    const shape = itemAt(copied, 0);
    const style = capturePptxShapeFormat(shape, profile, false, copyNamespaces);
    const properties = pptxDrawingFormatProperties(shape);
    if (!properties) throw new Error('PPTX clipboard source is missing shape properties');
    properties.children = style.properties;
    shape.children = style.style ? [properties, style.style] : [properties];
  } else if (request.native && request.purpose === 'animation') {
    const shape = itemAt(copied, 0);
    const identity = itemAt(identityNodes(shape), 0);
    identity.children = [];
    identity.attributes = identity.attributes.filter(({ name }) => name.localName === 'id');
    shape.children = [identity];
  }
  const retained = new Map(copied.flatMap(shape => identityNodes(shape).flatMap(node => {
    const id = attribute(node, 'id');
    return id ? [[id, id] as const] : [];
  })));
  const detachedEndpoints = copied.reduce((total, shape) => total + pruneShapeLinks(shape, retained), 0);
  const omittedTriggers = request.includeTiming === false ? 0 : (slide.animations ?? []).filter((effect) =>
    effect.targetShapeId && retained.has(effect.targetShapeId) && effect.triggerShapeId && !retained.has(effect.triggerShapeId)).length;
  const timing = request.includeTiming === false ? undefined : captureSelectedTiming(firstChild(slideRoot, 'timing'), retained);
  if (timing) copyNamespaces(timing, [slideRoot]);
  const originalSlideParts = new Set(parts.slides.map((item) => item.partPath));
  const relationshipIds = usedRelationships(timing ? [...copied, timing] : copied, profile.relationshipAttributes);
  const relationships = context.slide.relationships.filter(({ id }: { id: string }) => relationshipIds.has(id));
  if (relationships.length !== relationshipIds.size) throw new Error('PPTX clipboard drawing references a missing source relationship');
  tree.children = elementChildren(tree).filter(({ name }) => ['nvGrpSpPr', 'grpSpPr'].includes(name.localName)).concat(copied);
  common.children = [tree];
  slideRoot.children = timing ? [common, timing] : [common];
  const result = { count: copied.length, hasTiming: !!timing,
    ...(detachedEndpoints || omittedTriggers ? { loss: { detachedEndpoints, omittedTriggers } } : {}) };
  const manifest = { version: 1, conformance: profile.conformance, slidePart };
  let contentBytes = Buffer.byteLength(JSON.stringify(slideRoot));
  if (contentBytes > maxContentBytes) throw new Error('PPTX copied object data is too large');
  const resources = trackParts(editableEntries, packageModel, relationships.filter(value =>
    value.targetMode === 'Internal' && !originalSlideParts.has(relationTarget(value))).map(relationTarget), part => {
    const bytes = editableEntries.get(part);
      if (!bytes) throw new Error('Missing PPTX clipboard resource: ' + part);
      contentBytes += bytes.byteLength;
    if (contentBytes > maxContentBytes) throw new Error('PPTX copied object data is too large');
  });
  if (request.native) {
    const assets = [...resources].map(part => {
      const bytes = editableEntries.get(part);
      const mimeType = partTypes(packageModel, part);
      if (!bytes || !mimeType) throw new Error('Missing copied PPTX part: ' + part);
      return { part, mimeType, relationships: pptxRelationshipsFor(packageModel, part), dataBase64: Buffer.from(bytes).toString('base64') };
    });
    return { ...result, fragment: { manifest, source: slideRoot, relationships, assets } };
  }
  const fragment = new Map<string, Uint8Array>();
  writeArchiveText(fragment, contentTypes, '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  writeArchiveText(fragment, manifestPath, JSON.stringify(manifest));
  writeArchiveText(fragment, slidePart, serializeOoxmlXml(slideDocument));
  const slideType = partTypes(packageModel, slidePart);
  if (!slideType) throw new Error('Missing PPTX clipboard slide content type');
  const overrides: Record<string, string> = { [manifestPath]: 'application/json', [slidePart]: slideType };
  for (const part of resources) {
    const bytes = editableEntries.get(part);
    const mimeType = partTypes(packageModel, part);
    if (!bytes || !mimeType) throw new Error('Missing copied PPTX part: ' + part);
    fragment.set(part, bytes);
    overrides[part] = mimeType;
  }
  updateOoxmlContentTypes(fragment, { overrides });
  if (relationships.length) updateOoxmlRelationships(fragment, slidePart, { upsert: relationships });
  for (const resource of resources) {
    const relations = pptxRelationshipsFor(packageModel, resource);
    if (relations.length) updateOoxmlRelationships(fragment, resource, { upsert: relations });
  }
  const bytes = writeOoxmlArchive(fragment);
  if (bytes.byteLength > maxArchiveBytes) throw new Error('PPTX copied object data is too large');
  return { ...result, dataBase64: Buffer.from(bytes).toString('base64') };
}

export { copyNamespaces, directShapes, identityNodes, partTypes, partsComparisonKey, pruneShapeLinks,
  relationTarget, remapRelationshipAttributes, trackParts, usedRelationships };
