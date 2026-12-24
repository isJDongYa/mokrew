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
import { optionalField } from '@mokrew/contracts/field-values';
import type { PptxMediaChanges, PptxMediaSourceLink } from '../ast/mediaResources.js';
import type { PresentationEdit, SlideChangeSnapshot } from '../presentationTypes.js';
import type { SlideEditContext } from '../presentation/editorXmlSupport.js';
import type { PresentationDrawing, PresentationNamespaces, PresentationSlide } from '../presentationTypes.js';
import type { OoxmlRelationshipMutation, OoxmlXmlElement, OoxmlXmlNode } from '@mokrew/document/opc/ooxml/index';
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlElement, ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE, PPTX_MEDIA_TRACK_EXTENSION, PPTX_MEDIA_TRACK_RELATIONSHIP } from '../presentation/editorConstants.js';
import { relationshipAttributeValue } from '../presentation/editorSlideLifecycle.js';
import { removeUnusedPptxResourceRelationship } from '../presentation/editorShapesMedia.js';
import {
  attribute, deletePart, elementChildrenInNamespace, firstChild, firstChildInNamespace, firstDescendant, findParent,
  powerpoint2010Media, referencedPptxRelationshipIds, relativeTarget, requiredShape, slideEditContext,
} from '../presentation/editorXmlSupport.js';
import { appendPptxCaptionMarkup, createPptxMediaExtension, createPptxMediaPicture } from '../presentation/mediaMarkup.js';
import { writePptxContentDrawing } from './placeholderContent.js';

export function writePptxMediaInsertion(entries: Map<string, Uint8Array>, ast: SlideChangeSnapshot, { slideId, shapeId }: {slideId: string; shapeId: string}, transient: PresentationEdit['transientMedia']) {
  const changes = ast.mediaResourceChanges?.[slideId]?.[shapeId];
  const slide = ast.presentation.slides.find((candidate: PresentationSlide) => candidate.id === slideId);
  const shape = slide && findMediaShape(slide.elements, shapeId);
  if (shape && changes?.inserted !== undefined) {
    writeMediaShape(entries, slideId, shape, changes, ast.mediaAssets);
  } else if (transient) {
    writeMediaShape(entries, slideId, transient.shape, transient.changes, transient.assets);
  } else {
    throw new Error(`PPTX inserted media no longer has an AST shape or deletion snapshot: ${shapeId}`);
  }
}

export function writePptxMediaResources(entries: Map<string, Uint8Array>, ast: {presentation: {slides: readonly {id: string; elements: readonly PresentationDrawing[]}[]}; mediaResourceChanges?: SlideChangeSnapshot['mediaResourceChanges']; mediaAssets?: SlideChangeSnapshot['mediaAssets']}) {
  for (const slide of ast.presentation.slides) {
    const changes = ast.mediaResourceChanges?.[slide.id];
    if (!changes) continue;
    const media = new Map<string, PresentationDrawing>();
    collectMedia(slide.elements, media);
    for (const [shapeId, edit] of Object.entries(changes)) {
      if (edit.inserted !== undefined) continue;
      const element = media.get(shapeId);
      if (element) writeMediaShape(entries, slide.id, element, edit, ast.mediaAssets);
    }
  }
}

function findMediaShape(elements: readonly PresentationDrawing[], id: string): PresentationDrawing | undefined {
  for (const element of elements) {
    if (element.id === id && (element.type === 'audio' || element.type === 'video')) return element;
    const nested = element.children && findMediaShape(element.children, id);
    if (nested) return nested;
  }
  return undefined;
}

function collectMedia(elements: readonly PresentationDrawing[], media: Map<string, PresentationDrawing>) {
  for (const element of elements) {
    if (element.type === 'video' || element.type === 'audio') media.set(element.id, element);
    if (element.children) collectMedia(element.children, media);
  }
}

function writeMediaShape(entries: Map<string, Uint8Array>, slideId: string, element: PresentationDrawing, edit: PptxMediaChanges, assets: Readonly<Record<string, import('../ast/mediaResources.js').PptxMediaAsset | undefined>> | undefined) {
  const context = slideEditContext(entries, slideId);
  const { profile } = context.inspection;
  const upsert: OoxmlRelationshipMutation[] = [];
  const retire = new Set<string>();
  const displaced = new Set<string>();
  let picture: OoxmlXmlElement;
  if (edit.inserted !== undefined) {
    const shapeTree = firstDescendant(context.slideRoot, 'spTree');
    if (!shapeTree) throw new Error('PPTX slide has no native shape tree');
    picture = createPptxMediaPicture(profile, element);
    writePptxContentDrawing(shapeTree, picture, edit.placeholder);
    const type = profile.documentRelationships + '/' + element.type;
    if (edit.source?.externalSource) {
      if (!element.relationshipId) throw new Error('Missing PPTX media relationship');
      upsert.push({ id:element.relationshipId,type,target:edit.source.externalSource,targetMode:'External' });
    } else {
      if (!element.resourceId || !element.relationshipId) throw new Error('Missing PPTX media source');
      upsert.push(relationship(context,element.relationshipId,type,element.resourceId));
    }
  } else {
    picture = requiredShape(context.slideRoot, element.id);
  }

  if (edit.source && edit.source.externalSource === undefined) {
    writeAsset(context, assets, edit.source.resourceId);
    if (edit.inserted === undefined) {
      replaceMediaLinks(context, picture, element, edit.source, upsert, retire, displaced);
    }
  }

  let previousPoster: string | undefined;
  if (Object.hasOwn(edit, 'poster')) {
    const blip = firstChild(firstChild(picture, 'blipFill'), 'blip');
    if (!blip) throw new Error(`PPTX media shape has no poster blip: ${element.id}`);
    previousPoster = relationshipAttributeValue(blip, 'embed') ?? relationshipAttributeValue(blip, 'link');
    writeRelationshipAttribute(blip, profile, 'embed', edit.poster?.relationshipId, edit.poster !== null);
    setOoxmlAttribute(blip, ooxmlName('r', 'link', profile.relationshipAttributes), undefined);
    if (edit.poster) {
      writeAsset(context, assets, edit.poster.resourceId);
      upsert.push(relationship(context, edit.poster.relationshipId, profile.documentRelationships + '/image', edit.poster.resourceId));
    }
  }

  if (edit.captions?.length) {
    const extension = powerpoint2010Media(picture) ?? installCaptionMedia(context, picture, element, edit, upsert);
    for (const caption of edit.captions) {
      writeAsset(context, assets, caption.resourceId);
      appendPptxCaptionMarkup(profile, picture, extension, caption);
      upsert.push(relationship(context, caption.relationshipId, PPTX_MEDIA_TRACK_RELATIONSHIP, caption.resourceId));
    }
  }
  if (edit.captionOrder) writeCaptionOrder(context, picture, edit.captionOrder, displaced, retire);
  const references = referencedPptxRelationshipIds(context.slideRoot);
  const removeIds = [...displaced].filter(id => !references.has(id));
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert, removeIds });
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  removeUnusedPptxResourceRelationship(context, previousPoster);
  discardUnreferencedPptxAssets(entries, retire, { cleanupUnusedDefaults: true });
}

// Reorder complete authored nodes, including any unrecognised attributes and
// alternate blob relationships. Never reconstruct a track from the active URL.
function writeCaptionOrder(context: SlideEditContext, picture: OoxmlXmlElement, order: readonly string[], displaced: Set<string>, retire: Set<string>) {
  const { profile } = context.inspection;
  const ns = OOXML_NAMESPACE.powerpoint2017MediaTracks;
  const media = powerpoint2010Media(picture);
  const extList = firstChildInNamespace(media, 'extLst', OOXML_NAMESPACE.powerpoint2010);
  const holder = elementChildrenInNamespace(extList, 'ext', profile.presentationml)
    .find(node => attribute(node, 'uri')?.toUpperCase() === PPTX_MEDIA_TRACK_EXTENSION);
  const tracks = firstChildInNamespace(holder, 'tracksInfo', ns);
  const list = firstChildInNamespace(tracks, 'trackLst', ns);
  if (!list && !order.length) return; // A staged track was dropped before first save.
  const nodes = elementChildrenInNamespace(list, 'track', ns);
  const byId = new Map(nodes.map(node => [attribute(node, 'id'), node]));
  if (!list || byId.size !== nodes.length || new Set(order).size !== order.length || order.some(id => !byId.has(id))) {
    throw new Error('PPTX media caption identity changed before compilation');
  }
  const selected = new Set(order);
  for (const [id, node] of byId) {
    if (id && selected.has(id)) continue;
    for (const { name, value } of node.attributes) {
      if (name.namespaceUri !== profile.relationshipAttributes || !['embed', 'link'].includes(name.localName)) continue;
      const link = context.slide.relationships.find((item) => item.id === value && item.type === PPTX_MEDIA_TRACK_RELATIONSHIP);
      if (!link) continue;
      displaced.add(link.id);
      if (link.targetMode === 'Internal' && link.resolvedTarget) retire.add(link.resolvedTarget.replace(/[?#].*$/u, ''));
    }
  }
  const trackNodes = new Set<OoxmlXmlNode>(nodes);
  let cursor = 0;
  list.children = list.children.flatMap(node => {
    if (!trackNodes.has(node)) return [node];
    const id = order[cursor++];
    if (id === undefined) return [];
    const track = byId.get(id);
    if (!track) throw new Error('PPTX media caption identity changed before compilation');
    return [track];
  });
}

function installCaptionMedia(context: SlideEditContext, picture: OoxmlXmlElement, element: PresentationDrawing, edit: PptxMediaChanges, upsert: OoxmlRelationshipMutation[]) {
  const primary = upsert.find(item => item.id === element.relationshipId)
    ?? context.slide.relationships.find((item) => item.id === element.relationshipId);
  if (!primary || !edit.captionMediaRelationshipId) {
    throw new Error(`PPTX captioned video has no native media relationship: ${element.id}`);
  }
  upsert.push({
    id: edit.captionMediaRelationshipId, type: MEDIA_RELATIONSHIP_TYPE, target: primary.target, ...optionalField('targetMode', primary.targetMode),
  });
  return createPptxMediaExtension(context.inspection.profile, picture, edit.captionMediaRelationshipId, primary.targetMode === 'External');
}

function replaceMediaLinks(context: SlideEditContext, picture: OoxmlXmlElement, element: PresentationDrawing, source: Extract<PptxMediaSourceLink, { resourceId: string }>, upsert: OoxmlRelationshipMutation[], retire: Set<string>, displaced: Set<string>) {
  const { profile } = context.inspection;
  const pml = profile.presentationml;
  const nonVisual = firstChildInNamespace(firstChildInNamespace(picture, 'nvPicPr', pml), 'nvPr', pml);
  const names = element.type === 'audio' ? ['audioFile', 'wavAudioFile'] : ['videoFile', 'quickTimeFile'];
  const primary = names.map(name => firstChildInNamespace(nonVisual, name, profile.drawingml)).find(Boolean);
  const extensions = firstChildInNamespace(nonVisual, 'extLst', pml);
  const marker = elementChildrenInNamespace(extensions, 'ext', pml)
    .find(item => attribute(item, 'uri')?.toUpperCase() === MEDIA_EXTENSION_URI);
  const modern = firstChildInNamespace(marker, 'media', OOXML_NAMESPACE.powerpoint2010);
  const selected = [
    [modern, source.extensionRelationshipId, MEDIA_RELATIONSHIP_TYPE, true],
    [primary, source.legacyRelationshipId, profile.documentRelationships + '/' + element.type, false],
  ] as const;
  const written = new Set<string>();
  for (const [authored, nextId, kind, extension] of selected) {
    if (!nextId) continue;
    if (!authored) throw new Error('PPTX source media relationship disappeared before writeback');
    const nativeLinks = authored.attributes.filter(({ name }) => name.namespaceUri === profile.relationshipAttributes
      && ['link', 'embed'].includes(name.localName));
    if (!nativeLinks[0]) throw new Error('PPTX source media relationship disappeared before writeback');
    for (const { name, value } of nativeLinks) {
      if (value !== nextId) displaced.add(value);
      const previous = context.slide.relationships.find((item) => item.id === value);
      if (previous?.targetMode === 'Internal' && previous.resolvedTarget) retire.add(previous.resolvedTarget.replace(/[?#].*$/u, ''));
      setOoxmlAttribute(authored, name, undefined);
    }
    const wav = authored.name.localName === 'wavAudioFile' && element.mimeType === 'audio/wav';
    const node = authored.name.localName === 'wavAudioFile' && !wav ? useAudioFile(picture, authored) : authored;
    setOoxmlAttribute(node, ooxmlName(nativeLinks[0].name.prefix, extension || wav ? 'embed' : 'link', profile.relationshipAttributes), nextId);
    if (written.has(nextId)) continue;
    written.add(nextId);
    upsert.push(relationship(context, nextId, kind, source.resourceId));
  }
}

function useAudioFile(picture: OoxmlXmlNode, wavAudioFile: OoxmlXmlElement) {
  const owner = findParent(picture, wavAudioFile);
  if (!owner) throw new Error('Missing PPTX XML parent');
  const { prefix, namespaceUri } = wavAudioFile.name;
  const replacement = ooxmlElement(ooxmlName(prefix, 'audioFile', namespaceUri),
    wavAudioFile.attributes.filter(({ name }) => name.namespaceUri === OOXML_NAMESPACE.xmlns), wavAudioFile.children);
  owner.children.splice(owner.children.indexOf(wavAudioFile), 1, replacement);
  return replacement;
}

function writeRelationshipAttribute(node: OoxmlXmlElement, profile: Pick<PresentationNamespaces, 'drawingml' | 'presentationml' | 'relationshipAttributes'>, name: string, id: string | undefined, declare: boolean) {
  if (declare) setOoxmlAttribute(node, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
  setOoxmlAttribute(node, ooxmlName('r', name, profile.relationshipAttributes), id);
}

function relationship(context: SlideEditContext, id: string, type: string, part: string) {
  return { id, type, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal' as const };
}

function writeAsset(context: SlideEditContext, assets: Readonly<Record<string, import('../ast/mediaResources.js').PptxMediaAsset | undefined>> | undefined, part: string) {
  const asset = assets?.[part];
  if (!asset) throw new Error('PPTX staged media bytes are missing: ' + part);
  const bytes = Buffer.from(asset.dataBase64, 'base64');
  const existing = context.entries.get(part);
  if (existing && !Buffer.from(existing).equals(bytes)) throw new Error('PPTX media collides with a source part: ' + part);
  if (!existing) context.entries.set(part, bytes);
  const mime = ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, part);
  if (mime !== asset.mimeType) updateOoxmlContentTypes(context.entries, { overrides: { [part]: asset.mimeType } });
}

export function discardUnreferencedPptxAssets(entries: Map<string, Uint8Array>, candidates: ReadonlySet<string>, { cleanupUnusedDefaults = false } = {}) {
  if (!candidates.size) return;
  const referenced = new Set<string>();
  for (const set of parseOoxmlPackageModel(entries, { allowUnnamedCustomProperties: true, packIri: true }).relationshipSets) {
    for (const link of set.relationships) {
      if (link.targetMode === 'Internal' && link.resolvedTarget) {
        referenced.add(link.resolvedTarget.replace(/[?#].*$/u, ''));
      }
    }
  }
  const unreferenced = [...candidates].filter(part => entries.has(part) && !referenced.has(part));
  if (!unreferenced.length) return;
  for (const part of unreferenced) deletePart(entries, part);
  updateOoxmlContentTypes(entries, {
    overrides: Object.fromEntries(unreferenced.map(part => [part, null])),
    ...(cleanupUnusedDefaults ? { cleanupOrphans: true, cleanupUnusedDefaults } : {}),
  });
}
