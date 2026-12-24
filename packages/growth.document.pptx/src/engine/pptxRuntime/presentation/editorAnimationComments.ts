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
import { itemAt } from '@mokrew/contracts/field-values';
import type { SlideEditContext } from '../presentation/editorXmlSupport.js';
import type { PresentationEdit, PresentationNamespaces } from '../presentationTypes.js';
import type { OoxmlArchiveEntries, OoxmlXmlDocument, OoxmlXmlElement } from '@mokrew/document/opc/ooxml/index';
import * as path from 'node:path';
import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import { ooxmlElement, ooxmlName, parseOoxmlXml, serializeOoxmlXml, setOoxmlAttribute } from '@mokrew/document/opc/ooxml/xmlAst';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';
import './shapeGrouping.js';
import './tableCreation.js';
import './chartCreation.js';
import './shapeArrangement.js';
import './transitionValidation.js';
import { COMMENTS_CONTENT_TYPE, COMMENT_AUTHORS_CONTENT_TYPE, LEGACY_COMMENT_PRESENCE_EXTENSION_URI } from './editorConstants.js';
import {
  slideEditContext, requiredShape, setElementText, allocateRelationshipId, allocatePart, relativeTarget,
  findParent, removeNode, root, elementChildren, elementChildrenInNamespace, firstChildInNamespace,
  firstChild, descendants, firstDescendant, attribute, validatedId, nonemptyString, string,
  nonnegativeInteger,
} from './editorXmlSupport.js';
import { relationshipReferences } from './editorSlideLifecycle.js';
import { powerpoint2010Media } from './editorXmlSupport.js';
import { applyPptxTimingTreeEdit, removeAnimationsForShape } from '../editor/timingTree.js';
export function applyPptxAnimationEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const requireShape = (id: string) => requiredShape(context.slideRoot, id);
  const hasTextShape = (id: string) => !!firstChild(requireShape(id), 'txBody');
  const requireMediaBookmark = (shapeId: string, name: string) => {
    const picture = requireShape(shapeId);
    mediaShapeKind(context, picture);
    const media = powerpoint2010Media(picture);
    if (!elementChildren(firstChild(media, 'bmkLst'), 'bmk').some(bookmark => attribute(bookmark, 'name') === name)) {
      throw new Error(`PPTX media bookmark was not found: ${name}`);
    }
  };
  applyPptxTimingTreeEdit({ ...context, requireShape, hasTextShape, requireMediaBookmark }, command);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(context.slideDocument));
}

function mediaShapeKind(context: SlideEditContext, picture: OoxmlXmlElement) {
  if (picture.name.localName !== 'pic') throw new TypeError('PPTX media playback target must be a picture shape');
  const mediaElement = ['audioFile', 'wavAudioFile', 'videoFile', 'quickTimeFile', 'media']
    .map((localName) => firstDescendant(picture, localName))
    .find(Boolean);
  const relationshipId = relationshipReferences(mediaElement)[0];
  const relationship = context.slide.relationships.find(({ id }: { id: string }) => id === relationshipId);
  const relationshipKind = relationship?.type.slice(relationship.type.lastIndexOf('/') + 1);
  if (['audioFile', 'wavAudioFile'].includes(mediaElement?.name.localName ?? '') || relationshipKind === 'audio') return 'audio';
  if (relationship?.resolvedTarget && ooxmlContentTypeForPart(context.inspection.packageModel.contentTypes, relationship.resolvedTarget)
    ?.startsWith('audio/')) return 'audio';
  if (mediaElement || relationshipKind === 'media' || relationshipKind === 'video') return 'video';
  throw new TypeError('PPTX media playback target is not audio or video');
}

export function applyPptxCommentEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
  const context = slideEditContext(entries, command.slideId);
  const commentId = validatedId(command.commentId, 'commentId');
  for (const relationship of context.slide.relationships.filter(({ type }: { type: string }) => type === `${context.inspection.profile.documentRelationships}/comments`)) {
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
          setElementText(itemAt(textElements, 0), text);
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

export function applyPptxAddCommentEdit(entries: Map<string, Uint8Array>, command: PresentationEdit, options: {
  clock?: { now(): Date }; authorOnly?: boolean; nativeIdentity?: {authorId: string; index: string};
} = {}) {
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
  writeArchiveText(entries, authors.partPath, serializeOoxmlXml(authors.document as OoxmlXmlDocument));
  if (!('slide' in context)) return;
  const target = ensureSlideCommentsPart(entries, context);
  target.root.children.push(createCommentElement(context.inspection.profile, {
    authorId: author.id,
    createdAt,
    index,
    text,
    x,
    y,
  }));
  writeArchiveText(entries, target.partPath, serializeOoxmlXml(target.document as OoxmlXmlDocument));
}

export function applyPptxCommentAuthorEdit(entries: Map<string, Uint8Array>, command: PresentationEdit) {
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

function legacyCommentAuthorPresenceCommand(command: PresentationEdit) {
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

function updateLegacyCommentAuthorPresence(author: OoxmlXmlElement, presence: {userId: string; providerId: string} | null) {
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

function pptxCommentDocuments(entries: OoxmlArchiveEntries, inspection: ReturnType<typeof inspectPptxPackage>) {
  const partPaths = new Set(inspection.parts.slides.flatMap(({ relationships }) => relationships
    .filter(({ type, targetMode, resolvedTarget }) => type === `${inspection.profile.documentRelationships}/comments`
      && targetMode === 'Internal' && entries.has(resolvedTarget))
    .map(({ resolvedTarget }) => resolvedTarget)));
  return [...partPaths].map((partPath) => {
    const document = parseOoxmlXml(readArchiveText(entries, partPath as string), partPath as string);
    return { partPath, document, root: root(document) };
  });
}

function ensureCommentAuthorsPart(entries: Map<string, Uint8Array>, context: Pick<SlideEditContext, 'inspection'>) {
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
  writeArchiveText(entries, partPath, serializeOoxmlXml(document as OoxmlXmlDocument));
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
  return { partPath, document, root: root(document as OoxmlXmlDocument) };
}

function selectCommentAuthor(authorRoot: OoxmlXmlElement | undefined, commentDocuments: ReturnType<typeof pptxCommentDocuments>, identity: {name: string; initials: string; id?: string}) {
  const authorElements = elementChildren(authorRoot, 'cmAuthor');
  const matching = authorElements.find((element) => identity.id !== undefined
    ? attribute(element, 'id') === identity.id
    : attribute(element, 'name') === identity.name && attribute(element, 'initials') === identity.initials);
  if (matching) {
    const id = attribute(matching, 'id');
    if (!id) throw new Error('Missing PPTX comment author identity');
    return { id, element: matching };
  }
  const declaredIds = new Set(authorElements.map((element) => attribute(element, 'id')).filter((id): id is string => id !== undefined && id !== ''));
  const referencedIds = new Set(commentDocuments.flatMap(({ root: commentRoot }) => descendants(commentRoot, 'cm')
    .map((comment) => attribute(comment, 'authorId')).filter((id): id is string => id !== undefined && id !== '')));
  const id = identity.id ?? (authorElements.length === 0 && referencedIds.size > 0
    ? [...referencedIds].sort(compareNumericText)[0]
    : allocateNumericTextIdentity(new Set([...declaredIds, ...referencedIds])));
  if (!authorRoot || !id) throw new Error('Missing PPTX comment author identity');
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

function nextCommentIndex(author: OoxmlXmlElement, commentDocuments: ReturnType<typeof pptxCommentDocuments>, authorId: string) {
  const values = [attribute(author, 'lastIdx'), ...commentDocuments.flatMap(({ root: commentRoot }) => descendants(commentRoot, 'cm')
    .filter((comment) => attribute(comment, 'authorId') === authorId)
    .map((comment) => attribute(comment, 'idx')))]
    .map(Number)
    .filter((value) => Number.isSafeInteger(value) && value >= 0);
  return String(Math.max(0, ...values) + 1);
}

function ensureSlideCommentsPart(entries: Map<string, Uint8Array>, context: SlideEditContext) {
  const relationships = context.slide.relationships.filter(({ type }: { type: string }) => type === `${context.inspection.profile.documentRelationships}/comments`);
  if (relationships.length > 1) throw new Error(`PPTX slide has multiple comment relationships: ${context.slide.partPath}`);
  const [relationship] = relationships;
  if (relationship) {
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
  writeArchiveText(entries, partPath, serializeOoxmlXml(document as OoxmlXmlDocument));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: COMMENTS_CONTENT_TYPE } });
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: allocateRelationshipId(context.slide.relationships),
    type: `${profile.documentRelationships}/comments`,
    target: relativeTarget(context.slide.partPath, partPath),
    targetMode: 'Internal',
  }] });
  return { partPath, document, root: root(document as OoxmlXmlDocument) };
}

function presentationDocument(profile: PresentationNamespaces, localName: string) {
  const xmlns = 'http://www.w3.org/2000/xmlns/';
  return {
    kind: 'document',
    declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
    children: [ooxmlElement(ooxmlName('p', localName, profile.presentationml), [
      { name: ooxmlName('xmlns', 'p', xmlns), value: profile.presentationml },
    ])],
  };
}

function createCommentElement(profile: PresentationNamespaces, comment: {authorId: string; createdAt: string; index: string; x: number; y: number; text: string}) {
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

function commentTimestamp(value: string | undefined, clock?: { now(): Date } | undefined) {
  const candidate = value === undefined ? clock?.now?.() : new Date(nonemptyString(value, 'comment createdAt'));
  if (!(candidate instanceof Date) || !Number.isFinite(candidate.valueOf())) throw new TypeError('PPTX comment createdAt must be a valid date-time');
  return candidate.toISOString();
}

function allocateNumericTextIdentity(ids: Set<string>) {
  let candidate = 0;
  while (ids.has(String(candidate))) candidate += 1;
  return String(candidate);
}

function compareNumericText(left: string, right: string) {
  const numeric = Number(left) - Number(right);
  return Number.isFinite(numeric) && numeric !== 0 ? numeric : left.localeCompare(right);
}

export { mediaShapeKind, removeAnimationsForShape };
