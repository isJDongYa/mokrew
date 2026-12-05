// @ts-nocheck
import { writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart, parseOoxmlPackageModel } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlName, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { MEDIA_RELATIONSHIP_TYPE, PPTX_MEDIA_TRACK_RELATIONSHIP } from '../presentation/editorConstants.js';
import { relationshipAttributeValue, relationshipReferences } from '../presentation/editorSlideLifecycle.js';
import { removeUnusedPptxResourceRelationship } from '../presentation/editorShapesMedia.js';
import {
  deletePart, firstChild, firstDescendant, insertBeforeNamedChildren, powerpoint2010Media, referencedPptxRelationshipIds, relativeTarget,
  requiredShape, slideEditContext,
} from '../presentation/editorXmlSupport.js';
import { appendPptxCaptionMarkup, createPptxMediaExtension, createPptxMediaPicture } from '../presentation/mediaMarkup.js';

export function writePptxMediaInsertion(entries, ast, { slideId, shapeId }, transient) {
  const changes = ast.mediaResourceChanges?.[slideId]?.[shapeId];
  const slide = ast.presentation.slides.find(candidate => candidate.id === slideId);
  const shape = slide && findMediaShape(slide.elements, shapeId);
  if (shape && changes?.inserted !== undefined) {
    writeMediaShape(entries, slideId, shape, changes, ast.mediaAssets);
  } else if (transient) {
    writeMediaShape(entries, slideId, transient.shape, transient.changes, transient.assets);
  } else {
    throw new Error(`PPTX inserted media no longer has an AST shape or deletion snapshot: ${shapeId}`);
  }
}

export function writePptxMediaResources(entries, ast) {
  for (const slide of ast.presentation.slides) {
    const changes = ast.mediaResourceChanges?.[slide.id];
    if (!changes) continue;
    const media = new Map();
    collectMedia(slide.elements, media);
    for (const [shapeId, edit] of Object.entries(changes)) {
      if (edit.inserted !== undefined) continue;
      const element = media.get(shapeId);
      if (element) writeMediaShape(entries, slide.id, element, edit, ast.mediaAssets);
    }
  }
}

function findMediaShape(elements, id) {
  for (const element of elements) {
    if (element.id === id && (element.type === 'audio' || element.type === 'video')) return element;
    const nested = element.children && findMediaShape(element.children, id);
    if (nested) return nested;
  }
}

function collectMedia(elements, media) {
  for (const element of elements) {
    if (element.type === 'video' || element.type === 'audio') media.set(element.id, element);
    if (element.children) collectMedia(element.children, media);
  }
}

function writeMediaShape(entries, slideId, element, edit, assets) {
  const context = slideEditContext(entries, slideId);
  const { profile } = context.inspection;
  const upsert = [];
  const retire = new Set();
  const displaced = new Set();
  let picture;
  if (edit.inserted !== undefined) {
    const shapeTree = firstDescendant(context.slideRoot, 'spTree');
    if (!shapeTree) throw new Error('PPTX slide has no native shape tree');
    picture = createPptxMediaPicture(profile, element);
    insertBeforeNamedChildren(shapeTree, picture, ['extLst']);
    upsert.push(relationship(context, element.relationshipId, profile.documentRelationships + '/' + element.type, element.resourceId));
  } else {
    picture = requiredShape(context.slideRoot, element.id);
  }

  if (edit.source) {
    writeAsset(context, assets, edit.source.resourceId);
    if (edit.inserted === undefined) {
      replaceMediaLinks(context, picture, element.type, edit.source, upsert, retire, displaced);
    }
  }

  let previousPoster;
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
  const references = referencedPptxRelationshipIds(context.slideRoot);
  const removeIds = [...displaced].filter(id => !references.has(id));
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert, removeIds });
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
  removeUnusedPptxResourceRelationship(context, previousPoster);
  discardUnreferencedPptxAssets(entries, retire, { cleanupUnusedDefaults: true });
}

function installCaptionMedia(context, picture, element, edit, upsert) {
  const primary = upsert.find(item => item.id === element.relationshipId)
    ?? context.slide.relationships.find(item => item.id === element.relationshipId);
  if (!primary || !edit.captionMediaRelationshipId) {
    throw new Error(`PPTX captioned video has no native media relationship: ${element.id}`);
  }
  upsert.push({
    id: edit.captionMediaRelationshipId, type: MEDIA_RELATIONSHIP_TYPE, target: primary.target, targetMode: primary.targetMode,
  });
  return createPptxMediaExtension(context.inspection.profile, picture, edit.captionMediaRelationshipId, primary.targetMode === 'External');
}

function replaceMediaLinks(context, picture, type, source, upsert, retire, displaced) {
  const { profile } = context.inspection;
  const extension = powerpoint2010Media(picture);
  const names = type === 'audio' ? ['audioFile', 'media'] : ['videoFile', 'quickTimeFile', 'media'];
  const primary = names.map(name => firstDescendant(picture, name)).find(Boolean);
  const primaryId = relationshipReferences(primary)[0];
  const extensionId = relationshipReferences(extension)[0];
  if (!primaryId) throw new Error('PPTX source media relationship disappeared before writeback');
  for (const previousId of new Set([primaryId, extensionId])) {
    const previous = context.slide.relationships.find(item => item.id === previousId);
    if (previous?.targetMode === 'Internal' && previous.resolvedTarget) {
      retire.add(previous.resolvedTarget.replace(/[?#].*$/u, ''));
    }
  }
  const selected = [[primary, primaryId, source.relationshipId, primary === extension ? MEDIA_RELATIONSHIP_TYPE : profile.documentRelationships + '/' + type]];
  if (extension && extension !== primary && extensionId) {
    selected.push([extension, extensionId, source.extensionRelationshipId ?? source.relationshipId, MEDIA_RELATIONSHIP_TYPE]);
  }
  const written = new Set();
  for (const [node, oldId, nextId, kind] of selected) {
    if (oldId !== nextId) displaced.add(oldId);
    for (const { name, value } of [...node.attributes]) {
      if (value !== oldId || name.namespaceUri !== profile.relationshipAttributes) continue;
      if (node === extension && name.localName === 'link') {
        setOoxmlAttribute(node, name, undefined);
        setOoxmlAttribute(node, ooxmlName(name.prefix, 'embed', name.namespaceUri), nextId);
      } else setOoxmlAttribute(node, name, nextId);
    }
    if (written.has(nextId)) continue;
    written.add(nextId);
    upsert.push(relationship(context, nextId, kind, source.resourceId));
  }
}

function writeRelationshipAttribute(node, profile, name, id, declare) {
  if (declare) setOoxmlAttribute(node, ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), profile.relationshipAttributes);
  setOoxmlAttribute(node, ooxmlName('r', name, profile.relationshipAttributes), id);
}

function relationship(context, id, type, part) {
  return { id, type, target: relativeTarget(context.slide.partPath, part), targetMode: 'Internal' };
}

function writeAsset(context, assets, part) {
  const asset = assets[part];
  if (!asset) throw new Error('PPTX staged media bytes are missing: ' + part);
  const bytes = Buffer.from(asset.dataBase64, 'base64');
  const existing = context.entries.get(part);
  if (existing && !Buffer.from(existing).equals(bytes)) throw new Error('PPTX media collides with a source part: ' + part);
  if (!existing) context.entries.set(part, bytes);
  const mime = ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, part);
  if (mime !== asset.mimeType) updateOoxmlContentTypes(context.entries, { overrides: { [part]: asset.mimeType } });
}

export function discardUnreferencedPptxAssets(entries, candidates, { cleanupUnusedDefaults = false } = {}) {
  if (!candidates.size) return;
  const referenced = new Set();
  for (const set of parseOoxmlPackageModel(entries).relationshipSets) {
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
