// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pptx/src/pptxRuntime/presentation/editorAnimationComments.mjs
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  cloneOoxmlNode,
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import { groupTopLevelPptxShapes, ungroupTopLevelPptxShape } from './shapeGrouping.js';
import { createPptxTableGraphicFrame } from './tableCreation.js';
import { createPptxChart } from './chartCreation.js';
import { arrangeTopLevelPptxShapes } from './shapeArrangement.js';
import { validatePptxTransitionEffect } from './transitionValidation.js';
import { SLIDE_CONTENT_TYPE, NOTES_CONTENT_TYPE, COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI, CHART_CONTENT_TYPE, IMAGE_FORMATS, VIDEO_FORMATS, AUDIO_FORMATS, SLIDE_SIZE_TYPES, CATEGORY_VALUE_CHARTS, INSERTABLE_PRESET_SHAPES, INSERTABLE_CONNECTOR_PRESETS, BASIC_ENTRANCE_ANIMATIONS, ANIMATION_TRIGGER_NODE_TYPES, SAFE_PPTX_TEXT_ACTIONS, PPTX_RELATIVE_SHAPE_ACTIONS, SECTION_EXTENSION_URI, MEDIA_EXTENSION_URI, MEDIA_RELATIONSHIP_TYPE } from './editorConstants.js';
import { slideEditContext, requiredSlide, requiredShape, drawingLockContext, setShapeLocks, directShapeIdentity, shapeLockEnabled, assertShapeUnlocked, explicitShapeTransform, assertShapeTransformUnlocked, selectedTopLevelShapes, assertShapeArrangementUnlocked, projectedArrangementBounds, allShapeNodes, shapeIdentity, placeholderType, ensureTextBody, createTextBody, replaceTextBodyParagraphs, paragraphElement, textCharacterPropertiesElement, tabStopListElement, highlightElement, runHyperlinkElement, textSpacingElement, bulletElement, textElement, ensureTransform, transformElement, ensureShapeProperties, setSolidFill, solidFillElement, setLine, removeFillChildren, replaceOrderedChildren, replaceString, distributeText, setElementText, validateParagraphs, validateBounds, allocateSlideId, allocateShapeId, allocateRelationshipId, allocateSiblingPart, allocatePart, relationshipPart, relativeTarget, deletePart, insertionPosition, existingPosition, insertElementAt, insertBeforeNamedChildren, ensureChild, findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace, firstChild, allDescendants, descendants, firstDescendant, attribute, elementText, paragraphAlignment, validateColor, validatedId, nonemptyString, string, safeInteger, positiveSafeInteger, nonnegativeInteger, finite, textCoordinate32, positiveFinite, nonnegativeFinite, percentageNumber, requiredBoolean, xmlToken } from './editorXmlSupport.js';
import { relationshipReferences } from './editorSlideLifecycle.js';
import { powerpoint2010Media } from './editorXmlSupport.js';
import { allocateTimeNodeId, applyPptxTimingTreeEdit, ensureTimingRoot, removeAnimationsForShape } from '../editor/timingTree.js';
export function applyPptxAnimationEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  context.requireShape = id => requiredShape(context.slideRoot, id);
  context.hasTextShape = id => !!firstChild(context.requireShape(id), 'txBody');
  context.requireMediaBookmark = (shapeId, name) => {
    const picture = context.requireShape(shapeId);
    mediaShapeKind(context, picture);
    const media = powerpoint2010Media(picture);
    if (!elementChildren(firstChild(media, 'bmkLst'), 'bmk').some(bookmark => attribute(bookmark, 'name') === name)) {
      throw new Error(`PPTX media bookmark was not found: ${name}`);
    }
  };
  applyPptxTimingTreeEdit(context, command);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

export function applyPptxMediaPlaybackEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const shapeId = validatedId(command.shapeId, 'shapeId');
  const picture = requiredShape(context.slideRoot, shapeId);
  const kind = mediaShapeKind(context, picture);
  if (command.playback === null) {
    const timing = firstChild(context.slideRoot, 'timing');
    const mediaNodes = allDescendants(timing).filter((node) => ['audio', 'video'].includes(node.name.localName)
      && attribute(firstDescendant(node, 'spTgt'), 'spid') === shapeId);
    for (const mediaNode of mediaNodes) {
      const parent = findParent(timing, mediaNode);
      if (parent) removeNode(parent, mediaNode);
    }
    writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
    return;
  }
  const playback = command.playback && typeof command.playback === 'object' && !Array.isArray(command.playback)
    ? command.playback
    : command;
  if (playback.fullScreen !== undefined && kind !== 'video') throw new TypeError('PPTX fullScreen applies only to video');
  if (playback.narration !== undefined && kind !== 'audio') throw new TypeError('PPTX narration applies only to audio');
  const updates = ['volume', 'muted', 'playAcrossSlides', 'showWhenStopped', 'loop', 'rewind', 'fullScreen', 'narration', 'autoplay', 'startDelayMs']
    .filter((field) => playback[field] !== undefined);
  if (updates.length === 0) throw new TypeError('PPTX media playback edit must change at least one property');
  const { timing, rootChildren } = ensureTimingRoot(context);
  let mediaNode = allDescendants(timing).find((node) => node.name.localName === kind
    && attribute(firstChild(firstChild(firstChild(node, 'cMediaNode'), 'tgtEl'), 'spTgt'), 'spid') === shapeId);
  if (!mediaNode) {
    mediaNode = createMediaTimingNode(context, kind, shapeId, timing);
    rootChildren.children.push(mediaNode);
  }
  const common = firstChild(mediaNode, 'cMediaNode');
  const timeNode = firstChild(common, 'cTn');
  if (!common || !timeNode) throw new Error(`PPTX ${kind} timing node is malformed: ${shapeId}`);
  if (playback.volume !== undefined) setOoxmlAttribute(common, ooxmlName('', 'vol', ''), String(Math.round(percentageNumber(playback.volume, 'volume') * 1000)));
  if (playback.muted !== undefined) setOoxmlAttribute(common, ooxmlName('', 'mute', ''), requiredBoolean(playback.muted, 'muted') ? '1' : '0');
  if (playback.playAcrossSlides !== undefined) setOoxmlAttribute(common, ooxmlName('', 'numSld', ''), String(positiveSafeInteger(playback.playAcrossSlides, 'playAcrossSlides')));
  if (playback.showWhenStopped !== undefined) setOoxmlAttribute(common, ooxmlName('', 'showWhenStopped', ''), requiredBoolean(playback.showWhenStopped, 'showWhenStopped') ? '1' : '0');
  if (playback.loop !== undefined) {
    const loop = requiredBoolean(playback.loop, 'loop');
    const count = playback.repeatTimes !== undefined
      ? String(Math.round(playback.repeatTimes * 1000))
      : playback.repeatCountIndefinite || (loop && !playback.repeatDurationIndefinite) ? 'indefinite' : undefined;
    const duration = playback.repeatDurationIndefinite ? 'indefinite'
      : playback.repeatDurationMs === undefined ? undefined : String(playback.repeatDurationMs);
    setOoxmlAttribute(timeNode, ooxmlName('', 'repeatCount', ''), count);
    setOoxmlAttribute(timeNode, ooxmlName('', 'repeatDur', ''), duration);
  }
  if (playback.rewind !== undefined) setOoxmlAttribute(timeNode, ooxmlName('', 'fill', ''), requiredBoolean(playback.rewind, 'rewind') ? 'remove' : 'hold');
  if (playback.fullScreen !== undefined) setOoxmlAttribute(mediaNode, ooxmlName('', 'fullScrn', ''), requiredBoolean(playback.fullScreen, 'fullScreen') ? '1' : '0');
  if (playback.narration !== undefined) setOoxmlAttribute(mediaNode, ooxmlName('', 'isNarration', ''), requiredBoolean(playback.narration, 'narration') ? '1' : '0');
  if (playback.autoplay !== undefined || playback.startDelayMs !== undefined) {
    const auto = playback.autoplay === undefined || requiredBoolean(playback.autoplay, 'autoplay');
    const startDelay = nonnegativeInteger(playback.startDelayMs ?? 0, 'startDelayMs');
    const p = context.inspection.profile.presentationml;
    const name = value => ooxmlName('p', value, p);
    const current = firstChild(timeNode, 'stCondLst');
    const condition = ooxmlElement(name('cond'), [
      ...(auto ? [] : [{ name: ooxmlName('', 'evt', ''), value: 'onClick' }]),
      { name: ooxmlName('', 'delay', ''), value: String(auto ? startDelay : 0) },
    ], auto ? [] : [ooxmlElement(name('tgtEl'), [], [
      ooxmlElement(name('spTgt'), [{ name: ooxmlName('', 'spid', ''), value: shapeId }]),
    ])]);
    const replacement = ooxmlElement(name('stCondLst'), [], [condition]);
    if (current) timeNode.children.splice(timeNode.children.indexOf(current), 1, replacement);
    else timeNode.children.unshift(replacement);
  }
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function mediaShapeKind(context, picture) {
  if (picture.name.localName !== 'pic') throw new TypeError('PPTX media playback target must be a picture shape');
  const mediaElement = ['audioFile', 'wavAudioFile', 'videoFile', 'quickTimeFile', 'media']
    .map((localName) => firstDescendant(picture, localName))
    .find(Boolean);
  const relationshipId = relationshipReferences(mediaElement)[0];
  const relationship = context.slide.relationships.find(({ id }) => id === relationshipId);
  const relationshipKind = relationship?.type.slice(relationship.type.lastIndexOf('/') + 1);
  if (['audioFile', 'wavAudioFile'].includes(mediaElement?.name.localName) || relationshipKind === 'audio') return 'audio';
  if (relationship?.resolvedTarget && ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, relationship.resolvedTarget)
    ?.startsWith('audio/')) return 'audio';
  if (mediaElement || ['media', 'video'].includes(relationshipKind)) return 'video';
  throw new TypeError('PPTX media playback target is not audio or video');
}

function createMediaTimingNode(context, kind, shapeId, timing) {
  const p = context.inspection.profile.presentationml;
  return ooxmlElement(ooxmlName('p', kind, p), [], [
    ooxmlElement(ooxmlName('p', 'cMediaNode', p), [
      { name: ooxmlName('', 'vol', ''), value: '50000' },
      { name: ooxmlName('', 'mute', ''), value: '0' },
      { name: ooxmlName('', 'numSld', ''), value: '1' },
      { name: ooxmlName('', 'showWhenStopped', ''), value: '1' },
    ], [
      ooxmlElement(ooxmlName('p', 'cTn', p), [
        { name: ooxmlName('', 'id', ''), value: allocateTimeNodeId(timing) },
        { name: ooxmlName('', 'dur', ''), value: 'indefinite' },
        { name: ooxmlName('', 'fill', ''), value: 'hold' },
      ]),
      ooxmlElement(ooxmlName('p', 'tgtEl', p), [], [
        ooxmlElement(ooxmlName('p', 'spTgt', p), [{ name: ooxmlName('', 'spid', ''), value: shapeId }]),
      ]),
    ]),
  ]);
}

export function applyPptxCommentEdit(entries, command) {
  const context = slideEditContext(entries, command.slideId);
  const commentId = validatedId(command.commentId, 'commentId');
  for (const relationship of context.slide.relationships.filter(({ type }) => type === `${context.inspection.profile.documentRelationships}/comments`)) {
    if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) continue;
    const document = parseOoxmlXml(readArchiveText(entries, relationship.resolvedTarget), relationship.resolvedTarget);
    const documentRoot = root(document);
    const comment = descendants(documentRoot, 'cm').find((element) =>
      (attribute(element, 'id') ?? attribute(element, 'idx')) === commentId
      && (command.authorId === undefined || attribute(element, 'authorId') === command.authorId));
    if (!comment) continue;
    if (command.kind === 'presentation.deleteComment') {
      const parent = findParent(documentRoot, comment);
      if (!parent) throw new Error(`PPTX comment parent was not found: ${commentId}`);
      removeNode(parent, comment);
    } else {
      const updatesText = command.text !== undefined;
      const updatesPosition = command.x !== undefined || command.y !== undefined;
      const updatesDate = command.createdAt !== undefined;
      if (!updatesText && !updatesPosition && !updatesDate) throw new TypeError('PPTX comment update must change text, position, or createdAt');
      if ((command.x === undefined) !== (command.y === undefined)) throw new TypeError('PPTX comment position update requires both x and y');
      if (updatesText) {
        const text = string(command.text, 'text');
        const directText = firstChild(comment, 'text');
        const textElements = directText ? [directText] : descendants(comment, 't');
        if (textElements.length === 0) {
          comment.children.push(ooxmlElement(ooxmlName(comment.name.prefix, 'text', comment.name.namespaceUri), [], [{ kind: 'text', value: text }]));
        } else {
          setElementText(textElements[0], text);
          for (const extra of textElements.slice(1)) setElementText(extra, '');
        }
      }
      if (updatesPosition) {
        const position = firstChild(comment, 'pos') ?? ooxmlElement(ooxmlName(comment.name.prefix, 'pos', comment.name.namespaceUri));
        if (!firstChild(comment, 'pos')) comment.children.unshift(position);
        setOoxmlAttribute(position, ooxmlName('', 'x', ''), String(nonnegativeInteger(command.x, 'comment x')));
        setOoxmlAttribute(position, ooxmlName('', 'y', ''), String(nonnegativeInteger(command.y, 'comment y')));
      }
      if (updatesDate) setOoxmlAttribute(comment, ooxmlName('', 'dt', ''), commentTimestamp(command.createdAt));
    }
    writeArchiveText(entries, relationship.resolvedTarget, serializeOoxmlXml(document));
    return;
  }
  throw new Error(`PPTX comment was not found: ${commentId}`);
}

export function applyPptxAddCommentEdit(entries, command, options = {}) {
  const context = options.authorOnly ? { inspection: inspectPptxPackage(entries) } : slideEditContext(entries, command.slideId);
  const text = nonemptyString(command.text, 'comment text');
  const x = nonnegativeInteger(command.x, 'comment x');
  const y = nonnegativeInteger(command.y, 'comment y');
  const authorName = nonemptyString(command.authorName, 'comment author name');
  const authorInitials = nonemptyString(command.authorInitials, 'comment author initials');
  const createdAt = commentTimestamp(command.createdAt, options.clock);
  const comments = pptxCommentDocuments(entries, context.inspection);
  const authors = ensureCommentAuthorsPart(entries, context);
  const author = selectCommentAuthor(authors.root, comments, {
    name: authorName, initials: authorInitials, id: options.nativeIdentity?.authorId,
  });
  const index = options.nativeIdentity?.index ?? nextCommentIndex(author.element, comments, author.id);
  const lastIndex = Number(attribute(author.element, 'lastIdx')) || 0;
  setOoxmlAttribute(author.element, ooxmlName('', 'lastIdx', ''), String(Math.max(lastIndex, Number(index))));
  writeArchiveText(entries, authors.partPath, serializeOoxmlXml(authors.document));
  if (options.authorOnly) return;
  const target = ensureSlideCommentsPart(entries, context);
  target.root.children.push(createCommentElement(context.inspection.profile, {
    authorId: author.id,
    createdAt,
    index,
    text,
    x,
    y,
  }));
  writeArchiveText(entries, target.partPath, serializeOoxmlXml(target.document));
}

export function applyPptxCommentAuthorEdit(entries, command) {
  const inspection = inspectPptxPackage(entries);
  const part = inspection.parts.commentAuthors;
  if (!part?.partPath || !entries.has(part.partPath)) {
    throw new Error('PPTX comment author part was not found');
  }
  const authorId = validatedId(command.authorId, 'authorId');
  const name = nonemptyString(command.name, 'comment author name');
  const initials = nonemptyString(command.initials, 'comment author initials');
  const presence = legacyCommentAuthorPresenceCommand(command);
  const document = parseOoxmlXml(readArchiveText(entries, part.partPath), part.partPath);
  const author = elementChildren(root(document), 'cmAuthor')
    .find((element) => attribute(element, 'id') === authorId);
  if (!author) throw new Error(`PPTX comment author was not found: ${authorId}`);
  setOoxmlAttribute(author, ooxmlName('', 'name', ''), name);
  setOoxmlAttribute(author, ooxmlName('', 'initials', ''), initials);
  if (presence !== undefined) updateLegacyCommentAuthorPresence(author, presence);
  writeArchiveText(entries, part.partPath, serializeOoxmlXml(document));
}

function legacyCommentAuthorPresenceCommand(command) {
  const hasUserId = command.userId !== undefined;
  const hasProviderId = command.providerId !== undefined;
  if (hasUserId !== hasProviderId) {
    throw new TypeError('PPTX legacy comment author presence requires both userId and providerId');
  }
  if (!hasUserId) return undefined;
  if (command.userId === null || command.providerId === null) {
    if (command.userId !== null || command.providerId !== null) {
      throw new TypeError('PPTX legacy comment author presence userId and providerId must both be null when clearing');
    }
    return null;
  }
  return Object.freeze({
    userId: nonemptyString(command.userId, 'comment author presence userId'),
    providerId: nonemptyString(command.providerId, 'comment author presence providerId'),
  });
}

function updateLegacyCommentAuthorPresence(author, presence) {
  const namespaceUri = author.name.namespaceUri;
  let extensionList = firstChildInNamespace(author, 'extLst', namespaceUri);
  let extensions = elementChildrenInNamespace(extensionList, 'ext', namespaceUri)
    .filter((extension) => attribute(extension, 'uri') === LEGACY_COMMENT_PRESENCE_EXTENSION_URI);
  if (extensions.length > 1) throw new Error('PPTX legacy comment author has duplicate presence extensions');
  let extension = extensions[0];
  const existing = extension
    ? elementChildrenInNamespace(extension, 'presenceInfo', OOXML_NAMESPACE.powerpoint2012)
    : [];
  if (existing.length > 1) throw new Error('PPTX legacy comment author has duplicate presenceInfo elements');

  if (presence === null) {
    if (existing[0]) removeNode(extension, existing[0]);
    if (extension && elementChildren(extension).length === 0) removeNode(extensionList, extension);
    if (extensionList && elementChildren(extensionList).length === 0) removeNode(author, extensionList);
    return;
  }

  if (!extensionList) {
    extensionList = ooxmlElement(ooxmlName(author.name.prefix, 'extLst', namespaceUri));
    author.children.push(extensionList);
  }
  if (!extension) {
    extension = ooxmlElement(ooxmlName(author.name.prefix, 'ext', namespaceUri), [
      { name: ooxmlName('', 'uri', ''), value: LEGACY_COMMENT_PRESENCE_EXTENSION_URI },
    ]);
    extensionList.children.push(extension);
  }
  const node = existing[0] ?? ooxmlElement(ooxmlName('p15', 'presenceInfo', OOXML_NAMESPACE.powerpoint2012), [
    { name: ooxmlName('xmlns', 'p15', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.powerpoint2012 },
  ]);
  if (!existing[0]) extension.children.push(node);
  setOoxmlAttribute(node, ooxmlName('', 'userId', ''), presence.userId);
  setOoxmlAttribute(node, ooxmlName('', 'providerId', ''), presence.providerId);
}

function pptxCommentDocuments(entries, inspection) {
  const partPaths = new Set(inspection.parts.slides.flatMap(({ relationships }) => relationships
    .filter(({ type, targetMode, resolvedTarget }) => type === `${inspection.profile.documentRelationships}/comments`
      && targetMode === 'Internal' && entries.has(resolvedTarget))
    .map(({ resolvedTarget }) => resolvedTarget)));
  return [...partPaths].map((partPath) => {
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    return { partPath, document, root: root(document) };
  });
}

function ensureCommentAuthorsPart(entries, context) {
  const existing = context.inspection.parts.commentAuthors;
  if (existing) {
    const document = parseOoxmlXml(readArchiveText(entries, existing.partPath), existing.partPath);
    return { partPath: existing.partPath, document, root: root(document) };
  }
  const profile = context.inspection.profile;
  const directory = path.posix.dirname(context.inspection.parts.presentation);
  const preferredPart = path.posix.join(directory, 'commentAuthors.xml');
  const partPath = entries.has(preferredPart) ? allocatePart(entries, directory, 'commentAuthors', '.xml') : preferredPart;
  const document = presentationDocument(profile, 'cmAuthorLst');
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: COMMENT_AUTHORS_CONTENT_TYPE } });
  const presentationRelationships = pptxRelationshipsFor(
    context.inspection.packageModel,
    context.inspection.parts.presentation,
  );
  updateOoxmlRelationships(entries, context.inspection.parts.presentation, { upsert: [{
    id: allocateRelationshipId(presentationRelationships),
    type: `${profile.documentRelationships}/commentAuthors`,
    target: relativeTarget(context.inspection.parts.presentation, partPath),
    targetMode: 'Internal',
  }] });
  return { partPath, document, root: root(document) };
}

function selectCommentAuthor(authorRoot, commentDocuments, identity) {
  const authorElements = elementChildren(authorRoot, 'cmAuthor');
  const matching = authorElements.find((element) => identity.id !== undefined
    ? attribute(element, 'id') === identity.id
    : attribute(element, 'name') === identity.name && attribute(element, 'initials') === identity.initials);
  if (matching) return { id: attribute(matching, 'id'), element: matching };
  const declaredIds = new Set(authorElements.map((element) => attribute(element, 'id')).filter(Boolean));
  const referencedIds = new Set(commentDocuments.flatMap(({ root: commentRoot }) => descendants(commentRoot, 'cm')
    .map((comment) => attribute(comment, 'authorId')).filter(Boolean)));
  const id = identity.id ?? (authorElements.length === 0 && referencedIds.size > 0
    ? [...referencedIds].sort(compareNumericText)[0]
    : allocateNumericTextIdentity(new Set([...declaredIds, ...referencedIds])));
  const element = ooxmlElement(ooxmlName(authorRoot.name.prefix, 'cmAuthor', authorRoot.name.namespaceUri), [
    { name: ooxmlName('', 'id', ''), value: id },
    { name: ooxmlName('', 'name', ''), value: identity.name },
    { name: ooxmlName('', 'initials', ''), value: identity.initials },
    { name: ooxmlName('', 'lastIdx', ''), value: '0' },
    { name: ooxmlName('', 'clrIdx', ''), value: String(Number(id) % 10) },
  ]);
  authorRoot.children.push(element);
  return { id, element };
}

function nextCommentIndex(author, commentDocuments, authorId) {
  const values = [attribute(author, 'lastIdx'), ...commentDocuments.flatMap(({ root: commentRoot }) => descendants(commentRoot, 'cm')
    .filter((comment) => attribute(comment, 'authorId') === authorId)
    .map((comment) => attribute(comment, 'idx')))]
    .map(Number)
    .filter((value) => Number.isSafeInteger(value) && value >= 0);
  return String(Math.max(0, ...values) + 1);
}

function ensureSlideCommentsPart(entries, context) {
  const relationships = context.slide.relationships.filter(({ type }) => type === `${context.inspection.profile.documentRelationships}/comments`);
  if (relationships.length > 1) throw new Error(`PPTX slide has multiple comment relationships: ${context.slide.partPath}`);
  if (relationships.length === 1) {
    const relationship = relationships[0];
    if (relationship.targetMode !== 'Internal' || !entries.has(relationship.resolvedTarget)) {
      throw new Error(`PPTX slide comment relationship is invalid: ${context.slide.partPath}`);
    }
    const document = parseOoxmlXml(readArchiveText(entries, relationship.resolvedTarget), relationship.resolvedTarget);
    return { partPath: relationship.resolvedTarget, document, root: root(document) };
  }
  const profile = context.inspection.profile;
  const directory = path.posix.join(path.posix.dirname(context.inspection.parts.presentation), 'comments');
  const partPath = allocatePart(entries, directory, 'comments', '.xml');
  const document = presentationDocument(profile, 'cmLst');
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: COMMENTS_CONTENT_TYPE } });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: allocateRelationshipId(context.slide.relationships),
    type: `${profile.documentRelationships}/comments`,
    target: relativeTarget(context.slide.partPath, partPath),
    targetMode: 'Internal',
  }] });
  return { partPath, document, root: root(document) };
}

function presentationDocument(profile, localName) {
  const xmlns = 'http://www.w3.org/2000/xmlns/';
  return {
    kind: 'document',
    declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
    children: [ooxmlElement(ooxmlName('p', localName, profile.presentationml), [
      { name: ooxmlName('xmlns', 'p', xmlns), value: profile.presentationml },
    ])],
  };
}

function createCommentElement(profile, comment) {
  return ooxmlElement(ooxmlName('p', 'cm', profile.presentationml), [
    { name: ooxmlName('', 'authorId', ''), value: comment.authorId },
    { name: ooxmlName('', 'dt', ''), value: comment.createdAt },
    { name: ooxmlName('', 'idx', ''), value: comment.index },
  ], [
    ooxmlElement(ooxmlName('p', 'pos', profile.presentationml), [
      { name: ooxmlName('', 'x', ''), value: String(comment.x) },
      { name: ooxmlName('', 'y', ''), value: String(comment.y) },
    ]),
    ooxmlElement(ooxmlName('p', 'text', profile.presentationml), [], [{ kind: 'text', value: comment.text }]),
  ]);
}

function commentTimestamp(value, clock) {
  const candidate = value === undefined ? clock?.now?.() : new Date(nonemptyString(value, 'comment createdAt'));
  if (!(candidate instanceof Date) || !Number.isFinite(candidate.valueOf())) throw new TypeError('PPTX comment createdAt must be a valid date-time');
  return candidate.toISOString();
}

function allocateNumericTextIdentity(ids) {
  let candidate = 0;
  while (ids.has(String(candidate))) candidate += 1;
  return String(candidate);
}

function compareNumericText(left, right) {
  const numeric = Number(left) - Number(right);
  return Number.isFinite(numeric) && numeric !== 0 ? numeric : left.localeCompare(right);
}

export { mediaShapeKind, removeAnimationsForShape };
