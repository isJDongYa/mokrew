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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { compactPptxFields as compact } from '../ast/dictionary.js';
import type { PresentationDrawing, PresentationEdit, PresentationSlide } from '../presentationTypes.js';
import type {
  OoxmlArchiveEntries, OoxmlPackageModel, OoxmlPackageRelationship, OoxmlXmlDocument, OoxmlXmlElement,
} from '@mokrew/document/opc/ooxml/index';
import * as path from 'node:path';

import { readArchiveText, writeArchiveText } from '@mokrew/document/opc/opc/package';
import { updateOoxmlContentTypes } from '@mokrew/document/opc/ooxml/contentTypes';
import { OOXML_NAMESPACE } from '@mokrew/document/opc/ooxml/namespaces';
import { ooxmlContentTypeForPart } from '@mokrew/document/opc/ooxml/packageModel';
import { updateOoxmlRelationships } from '@mokrew/document/opc/ooxml/relationships';
import {
  ooxmlElement,
  ooxmlName,
  parseOoxmlXml,
  serializeOoxmlXml,
  setOoxmlAttribute,
} from '@mokrew/document/opc/ooxml/xmlAst';
import { PptxParseError, pptxRelationshipHint } from '../parser/diagnostics.js';
import { parsePptxUniversalMeasure } from './coordinates.js';
import { parsePptxTextBody } from './drawingModel.js';
import { inspectPptxPackage, pptxRelationshipsFor } from './package.js';

export const PPTX_MODERN_COMMENTS_NAMESPACE = OOXML_NAMESPACE.powerpoint2018Comments;
export const PPTX_MODERN_REACTIONS_NAMESPACE = OOXML_NAMESPACE.powerpoint2022Reactions;
export const PPTX_MODERN_COMMENTS_RELATIONSHIP = 'http://schemas.microsoft.com/office/2018/10/relationships/comments';
export const PPTX_MODERN_AUTHORS_RELATIONSHIP = 'http://schemas.microsoft.com/office/2018/10/relationships/authors';
export const PPTX_MODERN_COMMENTS_CONTENT_TYPE = 'application/vnd.ms-powerpoint.comments+xml';
export const PPTX_MODERN_AUTHORS_CONTENT_TYPE = 'application/vnd.ms-powerpoint.authors+xml';
export const PPTX_MODERN_COMMENT_EXTENSION_URI = '{6950BFC3-D8DA-4A85-94F7-54DA5524770B}';
export const pptxModernCommentCommands = new Set([
  'presentation.addModernComment', 'presentation.replyModernComment', 'presentation.updateModernComment',
  'presentation.deleteModernComment', 'presentation.addModernCommentReaction', 'presentation.deleteModernCommentReaction',
]);

const COMMENT_STATUSES = new Set(['active', 'resolved', 'closed']);
const GUID = /^\{[0-9A-F]{8}(?:-[0-9A-F]{4}){3}-[0-9A-F]{12}\}$/u;
const ROOT_COMMENT_FIELDS = Object.freeze([
  'x', 'y', 'title', 'startDate', 'dueDate', 'assignedAuthorIds', 'completionPercent', 'anchor',
] as const);
const UINT32_MAX = 4_294_967_295;
const ANCHOR_NAMESPACE_BY_LOCAL_NAME: Readonly<Record<string,string | undefined>> = Object.freeze({
  sldMkLst: OOXML_NAMESPACE.powerpoint2013Command,
  deMkLst: OOXML_NAMESPACE.drawing2013Command,
  txMkLst: OOXML_NAMESPACE.drawing2013Command,
  unknownAnchor: PPTX_MODERN_COMMENTS_NAMESPACE,
});
const DRAWING_MONIKER_TYPES = Object.freeze({
  spMk: 'shape',
  grpSpMk: 'group',
  graphicFrameMk: 'graphic-frame',
  cxnSpMk: 'connector',
  picMk: 'picture',
  inkMk: 'ink',
});
const ELEMENT_MONIKER_BY_TYPE: Readonly<Record<string, keyof typeof DRAWING_MONIKER_TYPES | undefined>> = Object.freeze({
  shape: 'spMk',
  group: 'grpSpMk',
  table: 'graphicFrameMk',
  chart: 'graphicFrameMk',
  diagram: 'graphicFrameMk',
  graphic: 'graphicFrameMk',
  connector: 'cxnSpMk',
  image: 'picMk',
  audio: 'picMk',
  video: 'picMk',
});
const COORDINATE_MIN = -27_273_042_329_600;
const COORDINATE_MAX = 27_273_042_316_900;

type ModernCommentContext = ReturnType<typeof modernEditContext>;
type ModernCommentSlide = { id: string; partPath: string };
type ModernCommentAuthor = {
  id: string;
  name: string;
  initials?: string;
  userId: string;
  providerId: string;
  partPath: string;
};
type CommentLocation = {slideId: string; slideCreationId?: number};
type DrawingAnchor = CommentLocation & {kind: 'drawing'; shapeId: string; objectType: string; creationId?: string};
type TextAnchor = CommentLocation & {kind: 'text'; shapeId?: string; wholeShape?: boolean; creationId?: string;
  start: number; length: number; contextLength?: number; contextHash?: number};
type SingleAnchor = DrawingAnchor | TextAnchor | (CommentLocation & {kind: 'slide'}) | {kind: 'unknown'};
export type CommentAnchor = SingleAnchor | {kind: 'omitted'} | {kind: 'multiple'; targets: readonly SingleAnchor[]};
type CommentAuthor = Omit<ModernCommentAuthor, 'partPath'>;
type CommentAttributes = {id: string; authorId: string; createdAt: string; status: string; text?: string};
type CommentLocationFields = {anchor: CommentAnchor; position?: {x: number; y: number}};
// In an update, clearing a property is distinct from leaving it untouched.
type ThreadFields = Partial<Pick<CommentLocationFields, 'anchor'> & Pick<CommentAttributes, 'status' | 'createdAt'> & {
  title: string; assignedAuthorIds: readonly string[]; completionPercent: number;
}> & {
  position?: CommentLocationFields['position'];
  text?: CommentAttributes['text'];
  startDate?: string | undefined;
  dueDate?: string | undefined;
};
type Reaction = {authorId: string; type: string; createdAt: string};
type CommentTarget = {commentId: string; replyId?: string};
export type ModernCommentEdit = {slideId: string; ownership?: PresentationEdit['ownership']} & (
  | {kind: 'insertThread'; node: CommentAttributes & CommentLocationFields; author: CommentAuthor}
  | (CommentTarget & (
      | {kind: 'insertReply'; node: CommentAttributes; author: CommentAuthor}
      | {kind: 'insertReaction'; node: Reaction; author: CommentAuthor}
      | {kind: 'deleteReaction'; authorId: string; type: string}
      | {kind: 'update'; fields: ThreadFields}
      | {kind: 'delete'}
    ))
);
type ModernCommentAuthors = ReadonlyMap<string, ModernCommentAuthor>;

export function parsePptxModernCommentAuthors(entries: OoxmlArchiveEntries, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, presentationPart: string) {
  const relationships = pptxRelationshipsFor(packageModel, presentationPart)
    .filter(({ type }) => type === PPTX_MODERN_AUTHORS_RELATIONSHIP);
  if (relationships.length > 1) throw new Error('PPTX has multiple modern comment author relationships');
  const relationship = relationships[0];
  if (!relationship) return new Map<string, ModernCommentAuthor>();
  const partPath = requiredInternalPart(entries, relationship, 'modern comment author');
  assertContentType(packageModel, partPath, PPTX_MODERN_AUTHORS_CONTENT_TYPE, 'modern comment author');
  if (pptxRelationshipsFor(packageModel, partPath).length > 0) {
    throw new Error('PPTX modern comment author part must not have relationships');
  }
  const partRoot = requiredRoot(entries, partPath, 'authorLst');
  const authors = new Map<string, ModernCommentAuthor>();
  for (const author of elementChildrenInNamespace(partRoot, 'author', PPTX_MODERN_COMMENTS_NAMESPACE)) {
    const id = standardGuid(attribute(author, 'id'), 'modern comment author id');
    if (authors.has(id)) throw new Error(`PPTX repeats modern comment author id: ${id}`);
    authors.set(id, Object.freeze(compact({
      id,
      name: requiredTextAttribute(author, 'name', 'modern comment author name'),
      initials: attribute(author, 'initials'),
      userId: requiredTextAttribute(author, 'userId', 'modern comment author userId'),
      providerId: requiredTextAttribute(author, 'providerId', 'modern comment author providerId'),
      partPath,
    })));
  }
  return authors;
}

export function parsePptxModernCommentsForSlide(entries: OoxmlArchiveEntries, packageModel: Parameters<typeof modernCommentPartForSlide>[1],
  slideRecord: ModernCommentSlide, authors: ModernCommentAuthors, elements: readonly PresentationDrawing[] = [],
  incomingMarkup: ReadonlyMap<string, OoxmlXmlDocument> | undefined, rawSlideRoot?: OoxmlXmlElement) {
  const target = modernCommentPartForSlide(entries, packageModel, slideRecord, { required: false, ...optionalField('incomingMarkup', incomingMarkup), ...optionalField('rawSlideRoot', rawSlideRoot) });
  if (!target) return Object.freeze([]);
  const seenIds = new Set<string>();
  return Object.freeze(elementChildrenInNamespace(target.root, 'cm', PPTX_MODERN_COMMENTS_NAMESPACE)
    .map((comment) => parseModernComment(comment, authors, target.partPath, seenIds, slideRecord, elements)));
}

/** Writes the accepted semantic change while retaining unrelated native markup in touched parts. */
export function writePptxModernCommentChange(entries: Map<string, Uint8Array>, change: ModernCommentEdit) {
  const context = modernEditContext(entries, change.slideId);
  const kind = change.kind;
  if (change.kind === 'insertThread') {
    ensureModernAuthor(entries, context, change.author);
    const target = ensureModernCommentPart(entries, context);
    if (!target.root) throw new Error('PPTX modern comment part has no root element');
    target.root.children.push(createModernComment(change.node));
    writeArchiveText(entries, target.partPath, serializeOoxmlXml(target.document));
    return;
  }

  const target = modernCommentPartForSlide(entries, context.inspection.packageModel, context.slide, { required: true });
  if (!target?.root) throw new Error('PPTX modern comment part is missing');
  const comment = elementChildrenInNamespace(target.root, 'cm', PPTX_MODERN_COMMENTS_NAMESPACE)
    .find((element) => attribute(element, 'id')?.toUpperCase() === change.commentId);
  if (!comment) throw new Error(`PPTX modern comment was not found: ${change.commentId}`);
  const node = change.replyId === undefined ? comment : modernReply(comment, change.replyId);
  if (change.kind === 'insertReply') {
    ensureModernAuthor(entries, context, change.author);
    let replyList = firstChildInNamespace(comment, 'replyLst', PPTX_MODERN_COMMENTS_NAMESPACE);
    if (!replyList) {
      replyList = ooxmlElement(ooxmlName('p188', 'replyLst', PPTX_MODERN_COMMENTS_NAMESPACE));
      insertBeforeNamedChildren(comment, replyList, ['txBody', 'extLst']);
    }
    replyList.children.push(createModernReply(change.node));
  } else if (change.kind === 'update') {
    writeModernCommentFields(node, change.fields);
  } else if (change.kind === 'delete') {
    if (change.replyId === undefined) removeNode(target.root, comment);
    else {
      const replyList = firstChildInNamespace(comment, 'replyLst', PPTX_MODERN_COMMENTS_NAMESPACE);
      removeNode(replyList, node);
      if (elementChildrenInNamespace(replyList, 'reply', PPTX_MODERN_COMMENTS_NAMESPACE).length === 0) removeNode(comment, replyList);
    }
  } else if (change.kind === 'insertReaction') {
    ensureModernAuthor(entries, context, change.author);
    addModernCommentReaction(node, change.node);
  } else if (change.kind === 'deleteReaction') {
    deleteModernCommentReaction(node, change.type, change.authorId);
  } else {
    throw new Error(`Unsupported PPTX modern comment change: ${kind}`);
  }
  writeArchiveText(entries, target.partPath, serializeOoxmlXml(target.document));
  if (change.kind === 'delete'
    && elementChildrenInNamespace(target.root, 'cm', PPTX_MODERN_COMMENTS_NAMESPACE).length === 0) {
    removeModernCommentPart(entries, context, target);
  }
  if (change.kind === 'delete' || change.kind === 'deleteReaction') pruneUnusedModernAuthors(entries);
}

export function normalizePptxModernCommentAuthor(command: PresentationEdit) {
  return compact({
    name: nonemptyString(command.authorName, 'modern comment author name'),
    initials: command.authorInitials === undefined ? undefined : string(command.authorInitials, 'modern comment author initials'),
    userId: nonemptyString(command.authorUserId, 'modern comment author userId'),
    providerId: nonemptyString(command.authorProviderId, 'modern comment author providerId'),
  });
}

export function normalizePptxModernCommentContent(command: PresentationEdit, clock: Parameters<typeof commentTimestamp>[1], reply = false) {
  return {
    createdAt: commentTimestamp(command.createdAt, clock),
    ...(command.text === undefined ? {} : {
      text: nonemptyString(command.text, reply ? 'modern comment reply text' : 'modern comment text'),
    }),
    status: 'active',
  };
}

export function normalizePptxModernCommentThread(command: PresentationEdit, slide: PresentationSlide) {
  return compact({
    position: optionalPosition(command),
    anchor: normalizedAnchorCommand(command.anchor, slide, slide.elements),
  });
}

export function assertPptxModernCommentReplyFields(command: PresentationEdit) {
  if (ROOT_COMMENT_FIELDS.some((field) => command[field] !== undefined)) {
    if (command.anchor !== undefined) throw new TypeError('PPTX modern comment reply cannot contain an anchor');
    throw new TypeError('PPTX modern comment reply cannot contain position or task properties');
  }
}

export function normalizePptxModernCommentUpdate(command: PresentationEdit, slide: PresentationSlide, authors: readonly { id: string }[]) {
  const fields: ThreadFields = {};
  if (command.text !== undefined) fields.text = command.text === null ? undefined : string(command.text, 'modern comment text');
  if (command.status !== undefined) {
    const status = string(command.status, 'modern comment status');
    if (!COMMENT_STATUSES.has(status)) throw new TypeError(`PPTX modern comment status is invalid: ${status}`);
    fields.status = status;
  }
  if (command.createdAt !== undefined) fields.createdAt = commentTimestamp(command.createdAt);
  if (command.anchor !== undefined) fields.anchor = normalizedAnchorCommand(command.anchor, slide, slide.elements);
  if (command.x !== undefined || command.y !== undefined) {
    if (command.x === undefined || command.y === undefined) throw new TypeError('PPTX modern comment position requires both x and y');
    if ((command.x === null) !== (command.y === null)) {
      throw new TypeError('PPTX modern comment position requires both coordinates or neither');
    }
    fields.position = command.x === null ? undefined : optionalPosition(command);
  }
  if (command.title !== undefined) fields.title = string(command.title, 'modern comment title');
  for (const field of ['startDate', 'dueDate'] as const) {
    if (command[field] === undefined) continue;
    fields[field] = command[field] === null ? undefined : normalizedDateTime(command[field], `modern comment ${field}`);
  }
  if (command.assignedAuthorIds !== undefined) {
    if (!isList(command.assignedAuthorIds)) throw new TypeError('PPTX modern comment assignedAuthorIds must be an array');
    const assignedAuthorIds = command.assignedAuthorIds.map((value) => standardGuid(value, 'modern comment assigned author id'));
    for (const authorId of assignedAuthorIds) {
      if (!authors.some(({ id }) => id === authorId)) throw new Error(`PPTX modern comment task references an unknown author: ${authorId}`);
    }
    fields.assignedAuthorIds = Object.freeze(assignedAuthorIds);
  }
  if (command.completionPercent !== undefined) {
    const completion = command.completionPercent;
    if (typeof completion !== 'number' || !Number.isFinite(completion) || completion < 0 || completion > 100) {
      throw new TypeError('PPTX modern comment completionPercent must be between 0 and 100');
    }
    if (Math.abs(completion * 100 - Math.round(completion * 100)) > Number.EPSILON * 100) {
      throw new TypeError('PPTX modern comment completionPercent must have no more than two decimal places');
    }
    fields.completionPercent = completion;
  }
  if (Object.keys(fields).length === 0) {
    throw new TypeError('PPTX modern comment update must change text, status, createdAt, position, or task properties');
  }
  return Object.freeze(fields);
}

export { commentTimestamp as pptxModernCommentTimestamp, standardGuid as pptxModernCommentId,
  reactionType as pptxModernCommentReactionType };

function parseModernComment(comment: OoxmlXmlElement, authors: ModernCommentAuthors, partPath: string, seenIds: Set<string>, slideRecord: ModernCommentSlide, elements: readonly PresentationDrawing[]) {
  const base = parseModernCommentProperties(comment, authors, seenIds, 'modern comment');
  const anchor = parseModernCommentAnchors(elementChildren(comment).filter(isModernCommentAnchor), slideRecord, elements);
  const position = firstChildInNamespace(comment, 'pos', PPTX_MODERN_COMMENTS_NAMESPACE);
  const replyList = firstChildInNamespace(comment, 'replyLst', PPTX_MODERN_COMMENTS_NAMESPACE);
  const assignedAuthorIds = modernAuthorIdList(attribute(comment, 'assignedTo'), authors);
  return Object.freeze(compact({
    ...base,
    kind: 'modern',
    taskHistory: modernTaskHistory(comment),
    title: attribute(comment, 'title') ?? '',
    startDate: optionalValidDateTime(attribute(comment, 'startDate'), 'modern comment startDate'),
    dueDate: optionalValidDateTime(attribute(comment, 'dueDate'), 'modern comment dueDate'),
    assignedAuthorIds: Object.freeze(assignedAuthorIds),
    assignedAuthors: Object.freeze(assignedAuthorIds.map((authorId) => authors.get(authorId))),
    completionPercent: positiveFixedPercentage(attribute(comment, 'complete') ?? '0%', 'modern comment complete'),
    position: position ? Object.freeze({
      x: parsedCoordinate(attribute(position, 'x'), 'modern comment x'),
      y: parsedCoordinate(attribute(position, 'y'), 'modern comment y'),
    }) : undefined,
    anchor,
    replies: Object.freeze((replyList
      ? elementChildrenInNamespace(replyList, 'reply', PPTX_MODERN_COMMENTS_NAMESPACE)
      : []).map((reply) => parseModernCommentProperties(reply, authors, seenIds, 'modern comment reply'))),
    partPath,
  }));
}

function parseModernCommentProperties(node: OoxmlXmlElement, authors: ModernCommentAuthors, seenIds: Set<string>, label: string) {
  const id = standardGuid(attribute(node, 'id'), `${label} id`);
  if (seenIds.has(id)) throw new Error(`PPTX repeats ${label} id: ${id}`);
  seenIds.add(id);
  const authorId = standardGuid(attribute(node, 'authorId'), `${label} authorId`);
  const author = authors.get(authorId);
  if (!author) throw new Error(`PPTX ${label} references an unknown author: ${authorId}`);
  const status = attribute(node, 'status') ?? 'active';
  if (!COMMENT_STATUSES.has(status)) throw new Error(`PPTX ${label} status is invalid: ${status}`);
  const createdAt = validDateTime(attribute(node, 'created'), `${label} created`);
  const textBody = firstChildInNamespace(node, 'txBody', PPTX_MODERN_COMMENTS_NAMESPACE);
  return Object.freeze(compact({
    id,
    authorId,
    authorName: author.name,
    authorInitials: author.initials,
    authorUserId: author.userId,
    authorProviderId: author.providerId,
    status,
    createdAt,
    text: textBody ? parsePptxTextBody(textBody)?.text ?? '' : undefined,
    reactions: parseModernCommentReactions(node, authors, label),
  }));
}

function parseModernCommentReactions(node: OoxmlXmlElement, authors: ModernCommentAuthors, label: string) {
  const result: Readonly<{ type: string; authorId: string; authorName: string; authorInitials?: string;
    authorUserId: string; authorProviderId: string; createdAt: string }>[] = [];
  for (const reactions of modernReactionRoots(node)) {
    for (const reaction of elementChildrenInNamespace(reactions, 'rxn', PPTX_MODERN_REACTIONS_NAMESPACE)) {
      const type = reactionType(attribute(reaction, 'type'), `${label} reaction type`, Error);
      for (const instance of elementChildrenInNamespace(reaction, 'instance', PPTX_MODERN_REACTIONS_NAMESPACE)) {
        const authorId = standardGuid(attribute(instance, 'authorId'), `${label} reaction authorId`);
        const author = authors.get(authorId);
        if (!author) throw new Error(`PPTX ${label} reaction references an unknown author: ${authorId}`);
        result.push(Object.freeze(compact({
          type,
          authorId,
          authorName: author.name,
          authorInitials: author.initials,
          authorUserId: author.userId,
          authorProviderId: author.providerId,
          createdAt: validDateTime(attribute(instance, 'time'), `${label} reaction time`),
        })));
      }
    }
  }
  return Object.freeze(result);
}

function addModernCommentReaction(node: OoxmlXmlElement, value: Reaction) {
  const duplicate = modernReactionRoots(node).some((reactions) => (
    elementChildrenInNamespace(reactions, 'rxn', PPTX_MODERN_REACTIONS_NAMESPACE).some((reaction) => (
      attribute(reaction, 'type') === value.type
      && elementChildrenInNamespace(reaction, 'instance', PPTX_MODERN_REACTIONS_NAMESPACE)
        .some((instance) => attribute(instance, 'authorId')?.toUpperCase() === value.authorId)
    ))
  ));
  if (duplicate) throw new Error(`PPTX modern comment author ${value.authorId} already reacted with ${value.type}`);

  const roots = modernReactionRoots(node);
  const firstRoot = roots[0] ?? createModernReactionRoot(node);
  let reaction = roots.flatMap((rootNode) => elementChildrenInNamespace(
    rootNode,
    'rxn',
    PPTX_MODERN_REACTIONS_NAMESPACE,
  )).find((candidate) => attribute(candidate, 'type') === value.type);
  if (!reaction) {
    reaction = ooxmlElement(ooxmlName('p223', 'rxn', PPTX_MODERN_REACTIONS_NAMESPACE), [
      { name: ooxmlName('', 'type', ''), value: value.type },
    ]);
    firstRoot.children.push(reaction);
  }
  reaction.children.push(ooxmlElement(ooxmlName('p223', 'instance', PPTX_MODERN_REACTIONS_NAMESPACE), [
    { name: ooxmlName('', 'time', ''), value: value.createdAt },
    { name: ooxmlName('', 'authorId', ''), value: value.authorId },
  ]));
}

function createModernReactionRoot(node: OoxmlXmlElement) {
  let extensionList = firstChildInNamespace(node, 'extLst', PPTX_MODERN_COMMENTS_NAMESPACE);
  if (!extensionList) {
    extensionList = ooxmlElement(ooxmlName('p188', 'extLst', PPTX_MODERN_COMMENTS_NAMESPACE));
    node.children.push(extensionList);
  }
  const presentationNamespace = OOXML_NAMESPACE.presentationml;
  const extension = ooxmlElement(ooxmlName('p', 'ext', presentationNamespace), [
    { name: ooxmlName('xmlns', 'p', OOXML_NAMESPACE.xmlns), value: presentationNamespace },
  ]);
  const reactions = ooxmlElement(ooxmlName('p223', 'reactions', PPTX_MODERN_REACTIONS_NAMESPACE), [
    { name: ooxmlName('xmlns', 'p223', OOXML_NAMESPACE.xmlns), value: PPTX_MODERN_REACTIONS_NAMESPACE },
  ]);
  extension.children.push(reactions);
  extensionList.children.push(extension);
  return reactions;
}

function deleteModernCommentReaction(node: OoxmlXmlElement, type: string, authorId: string) {
  let removed = false;
  const extensionList = firstChildInNamespace(node, 'extLst', PPTX_MODERN_COMMENTS_NAMESPACE);
  for (const extension of modernReactionExtensions(node)) {
    for (const reactions of elementChildrenInNamespace(extension, 'reactions', PPTX_MODERN_REACTIONS_NAMESPACE)) {
      for (const reaction of elementChildrenInNamespace(reactions, 'rxn', PPTX_MODERN_REACTIONS_NAMESPACE)) {
        if (attribute(reaction, 'type') !== type) continue;
        for (const instance of [...elementChildrenInNamespace(reaction, 'instance', PPTX_MODERN_REACTIONS_NAMESPACE)]) {
          if (attribute(instance, 'authorId')?.toUpperCase() !== authorId) continue;
          removeNode(reaction, instance);
          removed = true;
        }
        if (elementChildrenInNamespace(reaction, 'instance', PPTX_MODERN_REACTIONS_NAMESPACE).length === 0) {
          removeNode(reactions, reaction);
        }
      }
      if (elementChildrenInNamespace(reactions, 'rxn', PPTX_MODERN_REACTIONS_NAMESPACE).length === 0) {
        removeNode(extension, reactions);
      }
    }
    if (elementChildren(extension).length === 0) removeNode(extensionList, extension);
  }
  if (extensionList && elementChildren(extensionList).length === 0) removeNode(node, extensionList);
  if (!removed) throw new Error(`PPTX modern comment reaction was not found: ${type} by ${authorId}`);
}

// Task records are metadata of the local thread. An anchor is descriptive,
// never an instruction to resolve another file or a provider account.
const taskNamespace='http://schemas.microsoft.com/office/powerpoint/2022/08/main';
function modernTaskHistory(comment: OoxmlXmlElement) {
  const tasks=modernReactionExtensions(comment).flatMap(ext=>elementChildrenInNamespace(ext,'taskDetails',taskNamespace));
  if(!tasks.length) return undefined;
  const parts=(node: OoxmlXmlElement | undefined,key: string)=>elementChildrenInNamespace(node,key,taskNamespace);
  const first=(node: OoxmlXmlElement | undefined,key: string)=>parts(node,key)[0];
  const events=tasks.flatMap(task=>parts(task,'history').flatMap(history=>parts(history,'event')));
  const kinds=['asgn','add','title','date','pcntCmplt','unasgnAll','undo','unknown'];
  return Object.freeze(events.map(event=>{
    const anchor=attribute(first(first(event,'anchr'),'comment'),'id');
    const action=elementChildren(event).find(({name})=>name.namespaceUri===taskNamespace && kinds.includes(name.localName));
    const kind=action?.name.localName;
    return Object.freeze(compact({
      id:attribute(event,'id'),time:attribute(event,'time'),authorId:attribute(first(event,'atrbtn'),'authorId'),
      commentId:anchor,
      kind,assigneeId:kind==='asgn'?attribute(action,'authorId'):undefined,
      value:['title','pcntCmplt'].includes(kind ?? '')?attribute(action,'val'):undefined,
      startDate:kind==='date'?attribute(action,'stDt'):undefined,dueDate:kind==='date'?attribute(action,'endDt'):undefined,
      undoEventId:kind==='undo'?attribute(action,'id'):undefined,
    }));
  }));
}

function modernReactionRoots(node: OoxmlXmlElement) {
  return modernReactionExtensions(node).flatMap((extension) => (
    elementChildrenInNamespace(extension, 'reactions', PPTX_MODERN_REACTIONS_NAMESPACE)
  ));
}

function modernReactionExtensions(node: OoxmlXmlElement) {
  const extensionList = firstChildInNamespace(node, 'extLst', PPTX_MODERN_COMMENTS_NAMESPACE);
  return elementChildren(extensionList, 'ext').filter(({ name }) => (
    name.namespaceUri === OOXML_NAMESPACE.presentationml
    || name.namespaceUri === OOXML_NAMESPACE.strictPresentationml
  ));
}

function modernEditContext(entries: OoxmlArchiveEntries, slideId: string) {
  const inspection = inspectPptxPackage(entries);
  const slide = inspection.parts.slides.find(({ id }: { id: string }) => id === String(slideId));
  if (!slide) throw new Error(`PPTX slide was not found: ${slideId}`);
  return { entries, inspection, slide };
}

function modernCommentExtensions(slideRoot: OoxmlXmlElement) {
  return elementChildren(slideRoot, 'extLst').flatMap((list) => elementChildren(list, 'ext'))
    .filter((element) => attribute(element, 'uri') === PPTX_MODERN_COMMENT_EXTENSION_URI);
}

// After a missing slide reference, locate the same fault on later slides.
// Only inspect sources with a unique modern relationship. Never follow a
// target or allow a secondary fault to replace the original rejection.
export function* locateMissingCommentReferences(cause: PptxParseError, slides: readonly import('./package.js').PptxSlidePart[], index: number, selectedSlideIds: ReadonlySet<string> | undefined, readRoot: (partPath: string) => OoxmlXmlElement) {
  const missing = [...cause.diagnostic.missingCommentReferences ?? []];
  for (let i = index + 1; i < slides.length && missing.length < 128; i++) {
    const slide = slides[i];
    if (!slide) continue;
    const { id, partPath, relationships } = slide;
    if (selectedSlideIds && !selectedSlideIds.has(id)) continue;
    const modern = relationships.filter(item => item.type === PPTX_MODERN_COMMENTS_RELATIONSHIP);
    if (modern.length !== 1 || !modern[0]) continue;
    yield;
    try {
      const extensions = modernCommentExtensions(readRoot(partPath));
      if (extensions.length <= 1 && !extensions.some(ext =>
        descendantsInNamespace(ext, 'commentRel', PPTX_MODERN_COMMENTS_NAMESPACE).length)) {
        missing.push({ partPath, relationshipId: modern[0].id });
      }
    } catch { break; }
  }
  const next = missing[1];
  if (!next) return cause;
  const basename = path.posix.basename(next.partPath);
  const label = /^slide[0-9]{1,10}\.xml$/iu.test(basename) ? basename : 'another slide';
  return new PptxParseError({
    ...cause.diagnostic, missingCommentReferences: missing,
    message: cause.message + '; missing commentRel on ' + label + pptxRelationshipHint(next.relationshipId)
      + (missing.length > 2 ? ' and others' : ''),
  }, cause);
}

function modernCommentPartForSlide(entries: OoxmlArchiveEntries, packageModel: Pick<OoxmlPackageModel, 'relationshipSets' | 'contentTypes' | 'propertyParts' | 'specialParts'>, slideRecord: ModernCommentSlide, { required, incomingMarkup, rawSlideRoot }: { required: boolean; incomingMarkup?: ReadonlyMap<string, OoxmlXmlDocument>; rawSlideRoot?: OoxmlXmlElement }) {
  // The reader already has the unprojected slide, including all MCE branches.
  // Writers continue to obtain a private mutable document.
  const slideDocument = rawSlideRoot ? undefined : parseOoxmlXml(readArchiveText(entries, slideRecord.partPath), slideRecord.partPath);
  const slideRoot = rawSlideRoot ?? root(slideDocument);
  if (!slideRoot) throw new Error('Missing modern comment owner: ' + slideRecord.partPath);
  const extension = modernCommentExtensions(slideRoot);
  if (extension.length > 1) throw new Error(`PPTX slide has multiple modern comment extensions: ${slideRecord.partPath}`);
  const commentRelations = extension.flatMap((element) => descendantsInNamespace(element, 'commentRel', PPTX_MODERN_COMMENTS_NAMESPACE));
  if (commentRelations.length > 1) throw new Error(`PPTX slide has multiple modern commentRel elements: ${slideRecord.partPath}`);
  const relationships = pptxRelationshipsFor(packageModel, slideRecord.partPath)
    .filter(({ type }) => type === PPTX_MODERN_COMMENTS_RELATIONSHIP);
  if (commentRelations.length === 0 && relationships.length === 0) {
    if (required) throw new Error(`PPTX slide has no modern comments: ${slideRecord.id}`);
    return undefined;
  }
  if (commentRelations.length !== 1 || relationships.length !== 1) {
    // A producer can drop the slide extension yet leave the native thread
    // relationship in place. Never guess its attachment or silently delete it.
    const remaining = relationships.length === 1 ? relationships[0] : undefined;
    const id = commentRelations.length === 1 && commentRelations[0] ? relationshipAttribute(commentRelations[0], 'id') : remaining?.id;
    throw new PptxParseError({
      code: 'broken-relationship',
      ...(remaining && !commentRelations.length ? {
        missingCommentReferences: [{ partPath: slideRecord.partPath, relationshipId: remaining.id }],
      } : {}),
      message: `PPTX modern commentRel and relationship must form one pair: ${slideRecord.partPath} `
        + `(${commentRelations.length} references, ${relationships.length} relationships)` + pptxRelationshipHint(id),
      location: {
        partPath: slideRecord.partPath,
        ...(id ? { relationshipId: id } : {}),
        ...(remaining?.targetMode === 'Internal' ? { target: remaining.target } : {}),
      },
    });
  }
  if (!commentRelations[0]) throw new Error('PPTX modern comment relationship is missing');
  const relationshipId = relationshipAttribute(commentRelations[0], 'id');
  const relationship = relationships.find(({ id }) => id === relationshipId);
  if (!relationship) throw new PptxParseError({
    code: 'broken-relationship',
    message: `PPTX modern comment relationship is missing: ${relationshipId ?? '<missing>'}`,
    location: { partPath: slideRecord.partPath, ...(relationshipId ? { relationshipId } : {}) },
  });
  const partPath = requiredInternalPart(entries, relationship, 'modern comment');
  assertContentType(packageModel, partPath, PPTX_MODERN_COMMENTS_CONTENT_TYPE, 'modern comment');
  const document = incomingMarkup?.get(partPath) ?? parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const partRoot = root(document);
  assertRoot(partRoot, 'cmLst', partPath);
  return { relationship, extension: extension[0], partPath, document, root: partRoot, slideDocument, slideRoot };
}

function ensureModernAuthor(entries: Map<string, Uint8Array>, context: ModernCommentContext, { id, name, initials, userId, providerId }: CommentAuthor) {
  const target = ensureModernAuthorPart(entries, context);
  const existing = elementChildrenInNamespace(target.root, 'author', PPTX_MODERN_COMMENTS_NAMESPACE)
    .find((author) => attribute(author, 'id')?.toUpperCase() === id);
  if (existing) return;
  const attributes = [
    { name: ooxmlName('', 'id', ''), value: id },
    { name: ooxmlName('', 'name', ''), value: name },
    ...(initials === undefined ? [] : [{ name: ooxmlName('', 'initials', ''), value: initials }]),
    { name: ooxmlName('', 'userId', ''), value: userId },
    { name: ooxmlName('', 'providerId', ''), value: providerId },
  ];
  const element = ooxmlElement(ooxmlName('p188', 'author', PPTX_MODERN_COMMENTS_NAMESPACE), attributes);
  if (!target.root) throw new Error('PPTX modern author part has no root element');
  target.root.children.push(element);
  writeArchiveText(entries, target.partPath, serializeOoxmlXml(target.document));
}

function ensureModernAuthorPart(entries: Map<string, Uint8Array>, context: ModernCommentContext) {
  const relationships = pptxRelationshipsFor(context.inspection.packageModel, context.inspection.parts.presentation)
    .filter(({ type }) => type === PPTX_MODERN_AUTHORS_RELATIONSHIP);
  if (relationships.length > 1) throw new Error('PPTX has multiple modern comment author relationships');
  if (relationships[0]) {
    const partPath = requiredInternalPart(entries, relationships[0], 'modern comment author');
    assertContentType(context.inspection.packageModel, partPath, PPTX_MODERN_AUTHORS_CONTENT_TYPE, 'modern comment author');
    const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
    const partRoot = root(document);
    assertRoot(partRoot, 'authorLst', partPath);
    return { partPath, document, root: partRoot };
  }
  const partPath = allocatePptxModernCommentPath(entries, context.inspection.parts.presentation, 'authors');
  const document = modernDocument('authorLst');
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: PPTX_MODERN_AUTHORS_CONTENT_TYPE } });
  updateOoxmlRelationships(entries, context.inspection.parts.presentation, { upsert: [{
    id: allocateRelationshipId(pptxRelationshipsFor(context.inspection.packageModel, context.inspection.parts.presentation)),
    type: PPTX_MODERN_AUTHORS_RELATIONSHIP,
    target: relativeTarget(context.inspection.parts.presentation, partPath),
    targetMode: 'Internal',
  }] });
  return { partPath, document, root: root(document) };
}

function ensureModernCommentPart(entries: Map<string, Uint8Array>, context: ModernCommentContext) {
  const existing = modernCommentPartForSlide(entries, context.inspection.packageModel, context.slide, { required: false });
  if (existing) return existing;
  const partPath = allocatePptxModernCommentPath(entries, context.inspection.parts.presentation, 'comments');
  const document = modernDocument('cmLst');
  writeArchiveText(entries, partPath, serializeOoxmlXml(document));
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: PPTX_MODERN_COMMENTS_CONTENT_TYPE } });
  const relationshipId = allocateRelationshipId(context.slide.relationships);
  updateOoxmlRelationships(entries, context.slide.partPath, { upsert: [{
    id: relationshipId,
    type: PPTX_MODERN_COMMENTS_RELATIONSHIP,
    target: relativeTarget(context.slide.partPath, partPath),
    targetMode: 'Internal',
  }] });
  const slideDocument = parseOoxmlXml(readArchiveText(entries, context.slide.partPath), context.slide.partPath);
  const slideRoot = root(slideDocument);
  if (!slideRoot) throw new Error('PPTX comment slide is missing its document element');
  let extensionList = firstChild(slideRoot, 'extLst');
  if (!extensionList) {
    extensionList = ooxmlElement(ooxmlName(slideRoot.name.prefix, 'extLst', slideRoot.name.namespaceUri));
    slideRoot.children.push(extensionList);
  }
  extensionList.children.push(ooxmlElement(ooxmlName(slideRoot.name.prefix, 'ext', slideRoot.name.namespaceUri), [
    { name: ooxmlName('', 'uri', ''), value: PPTX_MODERN_COMMENT_EXTENSION_URI },
  ], [
    ooxmlElement(ooxmlName('p188', 'commentRel', PPTX_MODERN_COMMENTS_NAMESPACE), [
      { name: ooxmlName('xmlns', 'p188', OOXML_NAMESPACE.xmlns), value: PPTX_MODERN_COMMENTS_NAMESPACE },
      { name: ooxmlName('xmlns', 'r', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.relationshipAttributes },
      { name: ooxmlName('r', 'id', OOXML_NAMESPACE.relationshipAttributes), value: relationshipId },
    ]),
  ]));
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(slideDocument));
  return { partPath, document, root: root(document) };
}

function createModernComment(value: CommentAttributes & CommentLocationFields) {
  const children = [
    ...modernCommentAnchorElements(value.anchor),
    ...(value.position ? [ooxmlElement(ooxmlName('p188', 'pos', PPTX_MODERN_COMMENTS_NAMESPACE), [
      { name: ooxmlName('', 'x', ''), value: String(value.position.x) },
      { name: ooxmlName('', 'y', ''), value: String(value.position.y) },
    ])] : []),
    ...(value.text === undefined ? [] : [modernTextBody(value.text)]),
  ];
  return ooxmlElement(ooxmlName('p188', 'cm', PPTX_MODERN_COMMENTS_NAMESPACE), modernCommentAttributes(value), children);
}

function createModernReply(value: CommentAttributes) {
  return ooxmlElement(ooxmlName('p188', 'reply', PPTX_MODERN_COMMENTS_NAMESPACE), modernCommentAttributes(value),
    value.text === undefined ? [] : [modernTextBody(value.text)]);

}

function modernCommentAttributes(value: CommentAttributes) {
  return [
    { name: ooxmlName('', 'id', ''), value: value.id },
    { name: ooxmlName('', 'authorId', ''), value: value.authorId },
    { name: ooxmlName('', 'status', ''), value: value.status },
    { name: ooxmlName('', 'created', ''), value: value.createdAt },
  ];
}

function modernTextBody(text: string) {
  // The p188 extension imports the Transitional DrawingML schema for its own text body.
  const drawingml = OOXML_NAMESPACE.drawingml;
  return ooxmlElement(ooxmlName('p188', 'txBody', PPTX_MODERN_COMMENTS_NAMESPACE), [], [
    ooxmlElement(ooxmlName('a', 'bodyPr', drawingml)),
    ooxmlElement(ooxmlName('a', 'lstStyle', drawingml)),
    ooxmlElement(ooxmlName('a', 'p', drawingml), [], [
      ooxmlElement(ooxmlName('a', 'r', drawingml), [], [
        ooxmlElement(ooxmlName('a', 't', drawingml), [], [{ kind: 'text' as const, value: text }]),
      ]),
    ]),
  ]);
}

function writeModernCommentFields(node: OoxmlXmlElement, fields: ThreadFields) {
  if (Object.hasOwn(fields, 'text')) {
    const existing = firstChildInNamespace(node, 'txBody', PPTX_MODERN_COMMENTS_NAMESPACE);
    if (fields.text === undefined) {
      if (existing) removeNode(node, existing);
    } else {
      const textBody = modernTextBody(fields.text);
      if (existing) node.children[node.children.indexOf(existing)] = textBody;
      else insertBeforeNamedChildren(node, textBody, ['extLst']);
    }
  }
  for (const [field, attributeName] of [
    ['status', 'status'], ['createdAt', 'created'], ['title', 'title'],
    ['startDate', 'startDate'], ['dueDate', 'dueDate'],
  ] as const) {
    if (Object.hasOwn(fields, field)) setOoxmlAttribute(node, ooxmlName('', attributeName, ''), fields[field] || undefined);
  }
  if (fields.assignedAuthorIds) {
    setOoxmlAttribute(node, ooxmlName('', 'assignedTo', ''), fields.assignedAuthorIds.join(' ') || undefined);
  }
  if (Object.hasOwn(fields, 'completionPercent')) {
    const completion = fields.completionPercent;
    setOoxmlAttribute(node, ooxmlName('', 'complete', ''), completion === 0 ? undefined : `${completion}%`);
  }
  if (fields.anchor) {
    const anchors = elementChildren(node).filter(isModernCommentAnchor);
    const replacement = modernCommentAnchorElements(fields.anchor);
    if (anchors[0]) {
      const index = node.children.indexOf(anchors[0]);
      for (const anchor of anchors) removeNode(node, anchor);
      node.children.splice(index, 0, ...replacement);
    } else {
      for (const anchor of replacement) insertBeforeNamedChildren(node, anchor, ['pos', 'replyLst', 'txBody', 'extLst']);
    }
  }
  if (Object.hasOwn(fields, 'position')) {
    const existing = firstChildInNamespace(node, 'pos', PPTX_MODERN_COMMENTS_NAMESPACE);
    if (!fields.position) {
      if (existing) removeNode(node, existing);
    } else {
      const position = existing ?? ooxmlElement(ooxmlName('p188', 'pos', PPTX_MODERN_COMMENTS_NAMESPACE));
      setOoxmlAttribute(position, ooxmlName('', 'x', ''), String(fields.position.x));
      setOoxmlAttribute(position, ooxmlName('', 'y', ''), String(fields.position.y));
      if (!existing) insertBeforeNamedChildren(node, position, ['replyLst', 'txBody', 'extLst']);
    }
  }
}

function modernReply(comment: OoxmlXmlElement, replyId: string) {
  const reply = descendantsInNamespace(comment, 'reply', PPTX_MODERN_COMMENTS_NAMESPACE)
    .find((element) => attribute(element, 'id')?.toUpperCase() === replyId);
  if (!reply) throw new Error(`PPTX modern comment reply was not found: ${replyId}`);
  return reply;
}

function removeModernCommentPart(entries: Map<string, Uint8Array>, context: ModernCommentContext, target: NonNullable<ReturnType<typeof modernCommentPartForSlide>>) {
  updateOoxmlRelationships(entries, context.slide.partPath, { removeIds: [target.relationship.id] });
  const slideDocument = target.slideDocument;
  if (!slideDocument) throw new Error('PPTX modern comment slide document is missing');
  const slideRoot = target.slideRoot;
  const extensionList = firstChild(slideRoot, 'extLst');
  removeNode(extensionList, target.extension);
  if (elementChildren(extensionList).length === 0) removeNode(slideRoot, extensionList);
  writeArchiveText(entries, context.slide.partPath, serializeOoxmlXml(slideDocument));
  entries.delete(target.partPath);
  updateOoxmlContentTypes(entries, { overrides: { [target.partPath]: null }, cleanupOrphans: true, cleanupUnusedDefaults: true });
}

function pruneUnusedModernAuthors(entries: Map<string, Uint8Array>) {
  const inspection = inspectPptxPackage(entries);
  const referencedAuthorIds = new Set<string>();
  for (const slide of inspection.parts.slides) {
    const relationships = pptxRelationshipsFor(inspection.packageModel, slide.partPath)
      .filter(({ type }) => type === PPTX_MODERN_COMMENTS_RELATIONSHIP);
    for (const relationship of relationships) {
      const partPath = requiredInternalPart(entries, relationship, 'modern comment');
      const partRoot = requiredRoot(entries, partPath, 'cmLst');
      for (const node of [
        ...descendantsInNamespace(partRoot, 'cm', PPTX_MODERN_COMMENTS_NAMESPACE),
        ...descendantsInNamespace(partRoot, 'reply', PPTX_MODERN_COMMENTS_NAMESPACE),
      ]) {
        referencedAuthorIds.add(standardGuid(attribute(node, 'authorId'), 'modern comment authorId'));
      }
      for (const comment of descendantsInNamespace(partRoot, 'cm', PPTX_MODERN_COMMENTS_NAMESPACE)) {
        for (const event of modernTaskHistory(comment)??[]) {
          for(const id of [event.authorId,event.assigneeId]) if(id) referencedAuthorIds.add(id.toUpperCase());
        }
        for (const authorId of modernAuthorIdLexicalList(attribute(comment, 'assignedTo'))) {
          referencedAuthorIds.add(standardGuid(authorId, 'modern comment assigned author id'));
        }
      }
      for (const reaction of descendantsInNamespace(partRoot, 'instance', PPTX_MODERN_REACTIONS_NAMESPACE)) {
        referencedAuthorIds.add(standardGuid(attribute(reaction, 'authorId'), 'modern comment reaction author id'));
      }
    }
  }

  const authorRelationships = pptxRelationshipsFor(inspection.packageModel, inspection.parts.presentation)
    .filter(({ type }) => type === PPTX_MODERN_AUTHORS_RELATIONSHIP);
  if (authorRelationships.length > 1) throw new Error('PPTX has multiple modern comment author relationships');
  const relationship = authorRelationships[0];
  if (!relationship) {
    if (referencedAuthorIds.size > 0) throw new Error('PPTX modern comments have no author part');
    return;
  }
  const partPath = requiredInternalPart(entries, relationship, 'modern comment author');
  const document = parseOoxmlXml(readArchiveText(entries, partPath), partPath);
  const partRoot = root(document);
  assertRoot(partRoot, 'authorLst', partPath);
  const authors = elementChildrenInNamespace(partRoot, 'author', PPTX_MODERN_COMMENTS_NAMESPACE);
  const knownAuthorIds = new Set(authors.map((author) => standardGuid(attribute(author, 'id'), 'modern comment author id')));
  for (const authorId of referencedAuthorIds) {
    if (!knownAuthorIds.has(authorId)) throw new Error(`PPTX modern comment references an unknown author: ${authorId}`);
  }
  if (knownAuthorIds.size && referencedAuthorIds.size===knownAuthorIds.size) return;
  for (const author of authors) {
    if (!referencedAuthorIds.has(standardGuid(attribute(author, 'id'), 'modern comment author id'))) {
      removeNode(partRoot, author);
    }
  }
  if (elementChildrenInNamespace(partRoot, 'author', PPTX_MODERN_COMMENTS_NAMESPACE).length > 0) {
    writeArchiveText(entries, partPath, serializeOoxmlXml(document));
    return;
  }
  updateOoxmlRelationships(entries, inspection.parts.presentation, { removeIds: [relationship.id] });
  entries.delete(partPath);
  updateOoxmlContentTypes(entries, { overrides: { [partPath]: null }, cleanupOrphans: true, cleanupUnusedDefaults: true });
}

function modernDocument(localName: string): OoxmlXmlDocument {
  return {
    kind: 'document',
    declaration: { version: '1.0', encoding: 'UTF-8', standalone: 'yes' },
    children: [ooxmlElement(ooxmlName('p188', localName, PPTX_MODERN_COMMENTS_NAMESPACE), [
      { name: ooxmlName('xmlns', 'p188', OOXML_NAMESPACE.xmlns), value: PPTX_MODERN_COMMENTS_NAMESPACE },
      { name: ooxmlName('xmlns', 'a', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.drawingml },
    ])],
  };
}

function requiredRoot(entries: OoxmlArchiveEntries, partPath: string, localName: string) {
  const partRoot = root(parseOoxmlXml(readArchiveText(entries, partPath), partPath));
  assertRoot(partRoot, localName, partPath);
  return partRoot;
}

function assertRoot(partRoot: OoxmlXmlElement | undefined, localName: string, partPath: string): asserts partRoot is OoxmlXmlElement {
  if (partRoot?.name.localName !== localName || partRoot.name.namespaceUri !== PPTX_MODERN_COMMENTS_NAMESPACE) {
    throw new Error(`PPTX modern ${localName} root is invalid: ${partPath}`);
  }
}

function assertContentType(packageModel: Pick<OoxmlPackageModel, 'contentTypes'>, partPath: string, expected: string, label: string) {
  const actual = ooxmlContentTypeForPart(packageModel.contentTypes, partPath);
  if (actual !== expected) throw new Error(`PPTX ${label} content type is invalid: ${actual ?? '<missing>'}`);
}

function requiredInternalPart(entries: OoxmlArchiveEntries, relationship: OoxmlPackageRelationship, label: string): string {
  if (relationship.targetMode !== 'Internal') throw new Error(`PPTX ${label} relationship must be internal`);
  if (!relationship.resolvedTarget || !entries.has(relationship.resolvedTarget)) {
    throw new Error(`PPTX ${label} relationship target is missing: ${relationship.resolvedTarget ?? '<missing>'}`);
  }
  return relationship.resolvedTarget;
}

export function allocatePptxModernCommentPath(entries: Pick<OoxmlArchiveEntries, 'has'>, presentation: string, kind: string) {
  const directory = path.posix.join(path.posix.dirname(presentation), kind);
  if (kind === 'authors') {
    const preferred = path.posix.join(directory, 'authors.xml');
    if (!entries.has(preferred)) return preferred;
  }
  const stem = kind === 'authors' ? 'authors' : 'modernComments';
  for (let index = 1; index <= Number.MAX_SAFE_INTEGER; index += 1) {
    const candidate = path.posix.join(directory, `${stem}${index}.xml`);
    if (!entries.has(candidate)) return candidate;
  }
  throw new RangeError(`PPTX ${stem} part space is exhausted`);
}

function allocateRelationshipId(relationships: readonly {id: string}[]) {
  const ids = new Set(relationships.map(({ id }) => id));
  for (let index = 1; index <= Number.MAX_SAFE_INTEGER; index += 1) {
    const candidate = `rId${index}`;
    if (!ids.has(candidate)) return candidate;
  }
  throw new RangeError('PPTX relationship id space is exhausted');
}

function relativeTarget(sourcePart: string, targetPart: string): string {
  return path.posix.relative(path.posix.dirname(sourcePart), targetPart);
}

function optionalPosition(command: PresentationEdit) {
  if (command.x === undefined && command.y === undefined) return undefined;
  if (command.x === undefined || command.y === undefined) throw new TypeError('PPTX modern comment position requires both x and y');
  return Object.freeze({
    x: coordinate(command.x, 'modern comment x'),
    y: coordinate(command.y, 'modern comment y'),
  });
}

function commentTimestamp(value: string | undefined, clock?: { now(): Date } | undefined) {
  const candidate = value === undefined ? clock?.now?.() : new Date(nonemptyString(value, 'modern comment createdAt'));
  if (!(candidate instanceof Date) || !Number.isFinite(candidate.valueOf())) throw new TypeError('PPTX modern comment createdAt must be a valid date-time');
  return candidate.toISOString();
}

function validDateTime(value: string | undefined, label: string) {
  const text = nonemptyString(value, label);
  if (!Number.isFinite(new Date(text).valueOf())) throw new Error(`PPTX ${label} is invalid: ${text}`);
  return text;
}

function optionalValidDateTime(value: string | undefined, label: string) {
  return value === undefined ? undefined : validDateTime(value, label);
}

function normalizedDateTime(value: unknown, label: string) {
  const text = nonemptyString(value, label);
  const date = new Date(text);
  if (!Number.isFinite(date.valueOf())) throw new TypeError(`PPTX ${label} must be a valid date-time`);
  return date.toISOString();
}

function modernAuthorIdLexicalList(value: string | undefined) {
  const text = value?.trim() ?? '';
  return text ? text.split(/\s+/u) : [];
}

function modernAuthorIdList(value: string | undefined, authors: Pick<ReadonlySet<string>, 'has'>) {
  return modernAuthorIdLexicalList(value).map((item) => {
    const authorId = standardGuid(item, 'modern comment assigned author id');
    if (!authors.has(authorId)) throw new Error(`PPTX modern comment task references an unknown author: ${authorId}`);
    return authorId;
  });
}

function positiveFixedPercentage(value: string, label: string) {
  const text = nonemptyString(value, label).trim();
  if (!/^(?:(?:100)|(?:[0-9][0-9]?))(?:\.[0-9][0-9]?)?%$/u.test(text)) {
    throw new Error(`PPTX ${label} is not an ST_PositiveFixedPercentage: ${value}`);
  }
  return Number(text.slice(0, -1));
}

function standardGuid(value: string | undefined, label: string) {
  const id = nonemptyString(value, label).toUpperCase();
  if (!GUID.test(id)) throw new Error(`PPTX ${label} is not an ST_Guid: ${value}`);
  return id;
}

function reactionType(value: string | undefined, label = 'modern comment reactionType', ErrorType = TypeError) {
  if (typeof value !== 'string') throw new ErrorType(`PPTX ${label} must be a string`);
  if (!value.trim()) throw new ErrorType(`PPTX ${label} must not be empty`);
  return value;
}

function isModernCommentAnchor(node: OoxmlXmlElement) {
  return ANCHOR_NAMESPACE_BY_LOCAL_NAME[node.name.localName] === node.name.namespaceUri;
}

function parseModernCommentAnchors(nodes: OoxmlXmlElement[], slideRecord: ModernCommentSlide, elements: readonly PresentationDrawing[]): CommentAnchor {
  if (!nodes[0]) return Object.freeze({ kind: 'omitted' });
  if (nodes.length === 1) return parseModernCommentAnchor(nodes[0], slideRecord, elements);
  const localName = nodes[0].name.localName;
  if (!['deMkLst', 'txMkLst'].includes(localName) || nodes.some((node: OoxmlXmlElement) => node.name.localName !== localName)) {
    throw new Error('PPTX modern comment anchor has more than one kind of moniker list');
  }
  // The p188 choice allows repeated lists in the drawing or text branch. Their order is significant.
  return Object.freeze({
    kind: 'multiple',
    targets: Object.freeze(nodes.map(node => parseModernCommentAnchor(node, slideRecord, elements))),
  });
}

function parseModernCommentAnchor(node: OoxmlXmlElement, slideRecord: ModernCommentSlide, elements: readonly PresentationDrawing[]): SingleAnchor {
  if (node.name.localName === 'unknownAnchor') {
    if (elementChildren(node).length > 0) throw new Error('PPTX modern comment unknown anchor must be empty');
    return Object.freeze({ kind: 'unknown' });
  }
  if (node.name.localName === 'txMkLst') return parseTextCommentAnchor(node, slideRecord, elements);
  const slide = parseSlideMonikerSequence(node, slideRecord, node.name.localName === 'sldMkLst' ? 2 : 3);
  if (node.name.localName === 'sldMkLst') return Object.freeze({ kind: 'slide', ...slide });

  const moniker = elementChildren(node)[2];
  if (!moniker) throw new Error('PPTX modern comment anchor moniker is missing');
  const objectType = Object.entries(DRAWING_MONIKER_TYPES).find(([name]) => name === moniker.name.localName)?.[1];
  if (moniker.name.namespaceUri !== OOXML_NAMESPACE.drawing2013Command || !objectType) {
    throw new Error('PPTX modern comment drawing anchor has an invalid moniker sequence');
  }
  const shapeId = drawingElementId(attribute(moniker, 'id'), 'modern comment drawing anchor id');
  const matches = allSlideElements(elements).filter(({ id }) => String(id) === shapeId);
  if (!matches[0]) throw new Error(`PPTX modern comment drawing anchor was not found: ${shapeId}`);
  if (matches.length > 1) throw new Error(`PPTX modern comment drawing anchor is ambiguous: ${shapeId}`);
  const expectedMoniker = ELEMENT_MONIKER_BY_TYPE[matches[0].type];
  if (expectedMoniker !== moniker.name.localName) {
    throw new Error(`PPTX modern comment drawing anchor type does not match shape ${shapeId}`);
  }
  const creationId = attribute(moniker, 'creationId');
  return Object.freeze(compact({
    kind: 'drawing' as const,
    ...slide,
    shapeId,
    objectType,
    creationId: creationId === undefined ? undefined : standardGuid(creationId, 'modern comment drawing anchor creationId'),
  }));
}

function parseTextCommentAnchor(node: OoxmlXmlElement, slideRecord: ModernCommentSlide, elements: readonly PresentationDrawing[]): TextAnchor {
  const slide = parseSlideMonikerSequence(node, slideRecord, 3);
  const moniker = elementChildren(node)[2];
  if (!moniker) throw new Error('PPTX modern comment anchor moniker is missing');
  if (moniker.name.namespaceUri !== OOXML_NAMESPACE.drawing2013Command) {
    throw new Error('PPTX modern comment text anchor has an invalid moniker namespace');
  }
  if (moniker.name.localName === 'spMk') {
    const shapeId = drawingElementId(attribute(moniker, 'id'), 'modern comment text anchor shape id');
    const element = uniqueTextAnchorElement(elements, shapeId);
    const text = officeArtPlainText(element);
    const creationId = attribute(moniker, 'creationId');
    return Object.freeze(compact({
      kind: 'text' as const,
      ...slide,
      shapeId,
      wholeShape: true,
      creationId: creationId === undefined ? undefined : standardGuid(creationId, 'modern comment text shape creationId'),
      start: 0,
      length: text.length,
      contextLength: text.length,
      contextHash: officeArtTextHash(text),
    }));
  }
  if (moniker.name.localName !== 'txMk') {
    throw new Error('PPTX modern comment text anchor has an invalid moniker sequence');
  }
  const start = textRangeInteger(attribute(moniker, 'cp'), 'modern comment text anchor cp');
  const length = textRangeInteger(attribute(moniker, 'len') ?? '0', 'modern comment text anchor len');
  const children = elementChildren(moniker);
  if (children.length > 1 || (children[0]
    && (children[0].name.localName !== 'context'
      || children[0].name.namespaceUri !== OOXML_NAMESPACE.drawing2013Command))) {
    throw new Error('PPTX modern comment text anchor has an invalid context sequence');
  }
  const context = children[0];
  if (!context) return Object.freeze({ kind: 'text' as const, ...slide, start, length });
  const contextLength = unsignedInteger(attribute(context, 'len') ?? '0', 'modern comment text anchor context length');
  const contextHash = unsignedInteger(attribute(context, 'hash'), 'modern comment text anchor context hash');
  const matches = textAnchorMatches(elements, contextLength, contextHash);
  if (!matches[0]) {
    throw new Error(`PPTX modern comment text anchor context hash does not match slide text: ${contextHash}`);
  }
  if (matches.length > 1) {
    throw new Error(`PPTX modern comment text anchor context hash is ambiguous: ${contextHash}`);
  }
  const shapeId = String(matches[0].id);
  const text = officeArtPlainText(matches[0]);
  assertTextAnchorRange(start, length, text.length);
  return Object.freeze({
    kind: 'text' as const,
    ...slide,
    shapeId,
    start,
    length,
    contextLength,
    contextHash,
  });
}

function parseSlideMonikerSequence(node: OoxmlXmlElement, slideRecord: ModernCommentSlide, expectedLength: number) {
  const monikers = elementChildren(node);
  if (monikers.length !== expectedLength
    || monikers[0]?.name.localName !== 'docMk'
    || monikers[0]?.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2013Command
    || monikers[1]?.name.localName !== 'sldMk'
    || monikers[1]?.name.namespaceUri !== OOXML_NAMESPACE.powerpoint2013Command) {
    throw new Error('PPTX modern comment anchor has an invalid moniker sequence');
  }
  const slideId = drawingElementId(attribute(monikers[1], 'sldId'), 'modern comment anchor slide id');
  if (slideId !== String(slideRecord.id)) {
    throw new Error(`PPTX modern comment anchor slide ${slideId} does not match slide ${slideRecord.id}`);
  }
  const creationId = attribute(monikers[1], 'cId');
  return compact({
    slideId,
    slideCreationId: creationId === undefined ? undefined : unsignedInteger(creationId, 'modern comment anchor slide creation id'),
  });
}

function normalizedAnchorCommand(value: PresentationEdit['anchor'], slideRecord: ModernCommentSlide, elements: readonly PresentationDrawing[]): CommentAnchor {
  if (value === undefined) return Object.freeze({ kind: 'unknown' });
  if (!value || typeof value !== 'object' || isList(value)) {
    throw new TypeError('PPTX modern comment anchor must be an object');
  }
  const kind = string(value.kind, 'modern comment anchor kind');
  if (kind === 'multiple') {
    const { targets } = value;
    const candidates = targets ?? [];
    const firstKind = candidates[0]?.kind;
    if (!isList(targets) || targets.length < 2 || !firstKind || !['drawing', 'text'].includes(firstKind)
      || candidates.some(target => target?.kind !== firstKind)) {
      throw new TypeError('PPTX multiple modern comment anchors must contain at least two drawing anchors or at least two text anchors');
    }
    return Object.freeze({
      kind,
      targets: Object.freeze(candidates.map(target => {
        const item = normalizedAnchorCommand(target, slideRecord, elements);
        if (item.kind !== 'drawing' && item.kind !== 'text') throw new TypeError('Invalid PPTX multiple modern comment anchor');
        return item;
      })),
    });
  }
  if (kind === 'unknown' || kind === 'omitted' || kind === 'slide') {
    if (value.shapeId !== undefined) throw new TypeError(`PPTX modern comment ${kind} anchor must not contain shapeId`);
    return Object.freeze(kind === 'slide'
      ? { kind, slideId: String(slideRecord.id) }
      : { kind });
  }
  if (kind === 'text') {
    const shapeId = drawingElementId(value.shapeId, 'modern comment text anchor shapeId', TypeError);
    const element = uniqueTextAnchorElement(elements, shapeId, TypeError);
    const text = officeArtPlainText(element);
    if (value.wholeShape === true) {
      if (element.type !== 'shape') throw new TypeError('PPTX whole-shape text anchors require an ordinary shape');
      return Object.freeze({
        kind, slideId: String(slideRecord.id), shapeId, wholeShape: true,
        start: 0, length: text.length, contextLength: text.length, contextHash: officeArtTextHash(text),
      });
    }
    const start = textRangeCommandInteger(value.start, 'modern comment text anchor start');
    const length = textRangeCommandInteger(value.length, 'modern comment text anchor length');
    assertTextAnchorRange(start, length, text.length, TypeError);
    const contextHash = officeArtTextHash(text);
    if (textAnchorMatches(elements, text.length, contextHash).length > 1) {
      throw new Error(`PPTX modern comment text anchor context hash is ambiguous: ${contextHash}`);
    }
    return Object.freeze({
      kind,
      slideId: String(slideRecord.id),
      shapeId,
      start,
      length,
      contextLength: text.length,
      contextHash,
    });
  }
  if (kind !== 'drawing') {
    throw new TypeError('PPTX modern comment anchor kind must be omitted, unknown, slide, drawing, text, or multiple');
  }
  const shapeId = drawingElementId(value.shapeId, 'modern comment drawing anchor shapeId', TypeError);
  const matches = allSlideElements(elements).filter(({ id }) => String(id) === shapeId);
  if (!matches[0]) throw new Error(`PPTX modern comment drawing anchor was not found: ${shapeId}`);
  if (matches.length > 1) throw new Error(`PPTX modern comment drawing anchor is ambiguous: ${shapeId}`);
  const moniker = ELEMENT_MONIKER_BY_TYPE[matches[0].type];
  if (!moniker) throw new TypeError(`PPTX shape ${shapeId} cannot be used as a modern comment drawing anchor`);
  return Object.freeze({
    kind,
    slideId: String(slideRecord.id),
    shapeId,
    objectType: DRAWING_MONIKER_TYPES[moniker],
  });
}

function modernCommentAnchorElements(anchor: CommentAnchor) {
  if (anchor.kind === 'omitted') return [];
  if (anchor.kind === 'multiple') return anchor.targets.map(modernCommentAnchorElement);
  return [modernCommentAnchorElement(anchor)];
}

function modernCommentAnchorElement(anchor: SingleAnchor) {
  if (anchor.kind === 'unknown') {
    return ooxmlElement(ooxmlName('p188', 'unknownAnchor', PPTX_MODERN_COMMENTS_NAMESPACE));
  }
  const slideMonikers = [
    ooxmlElement(ooxmlName('pc', 'docMk', OOXML_NAMESPACE.powerpoint2013Command)),
    ooxmlElement(ooxmlName('pc', 'sldMk', OOXML_NAMESPACE.powerpoint2013Command), [
      { name: ooxmlName('', 'sldId', ''), value: anchor.slideId },
      ...(anchor.slideCreationId === undefined ? [] : [
        { name: ooxmlName('', 'cId', ''), value: String(anchor.slideCreationId) },
      ]),
    ]),
  ];
  const pcDeclaration = { name: ooxmlName('xmlns', 'pc', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.powerpoint2013Command };
  if (anchor.kind === 'slide') {
    return ooxmlElement(ooxmlName('pc', 'sldMkLst', OOXML_NAMESPACE.powerpoint2013Command), [pcDeclaration], slideMonikers);
  }
  const name = anchor.kind === 'text' ? 'txMkLst' : 'deMkLst';
  return ooxmlElement(ooxmlName('ac', name, OOXML_NAMESPACE.drawing2013Command), [
    { name: ooxmlName('xmlns', 'ac', OOXML_NAMESPACE.xmlns), value: OOXML_NAMESPACE.drawing2013Command },
    pcDeclaration,
  ], [...slideMonikers, commentDrawingMoniker(anchor)]);
}

function commentDrawingMoniker(anchor: DrawingAnchor | TextAnchor) {
  if (anchor.kind === 'text' && !anchor.wholeShape) {
    const context = anchor.contextHash === undefined ? [] : [
      ooxmlElement(ooxmlName('ac', 'context', OOXML_NAMESPACE.drawing2013Command), [
        ...(anchor.contextLength === undefined ? [] : [
          { name: ooxmlName('', 'len', ''), value: String(anchor.contextLength) },
        ]),
        { name: ooxmlName('', 'hash', ''), value: String(anchor.contextHash) },
      ]),
    ];
    return ooxmlElement(ooxmlName('ac', 'txMk', OOXML_NAMESPACE.drawing2013Command), [
      { name: ooxmlName('', 'cp', ''), value: String(anchor.start) },
      { name: ooxmlName('', 'len', ''), value: String(anchor.length) },
    ], context);
  }
  if (!anchor.shapeId) throw new TypeError('PPTX modern comment anchor shape is missing');
  const moniker = anchor.kind === 'text' ? 'spMk'
    : Object.entries(DRAWING_MONIKER_TYPES).find(([, type]) => type === anchor.objectType)?.[0];
  if (!moniker) throw new TypeError(`PPTX modern comment drawing anchor type is invalid: ${anchor.kind === 'drawing' ? anchor.objectType : anchor.kind}`);
  return ooxmlElement(ooxmlName('ac', moniker, OOXML_NAMESPACE.drawing2013Command), [
    { name: ooxmlName('', 'id', ''), value: anchor.shapeId },
    ...(anchor.creationId === undefined ? [] : [
      { name: ooxmlName('', 'creationId', ''), value: anchor.creationId },
    ]),
  ]);
}

function allSlideElements(elements?: readonly PresentationDrawing[]): PresentationDrawing[] {
  return (elements ?? []).flatMap((element) => [element, ...allSlideElements(element.children)]);
}

function uniqueTextAnchorElement(elements: readonly PresentationDrawing[], shapeId: string, ErrorType = Error) {
  const matches = allSlideElements(elements).filter(({ id }) => String(id) === shapeId);
  if (!matches[0]) throw new ErrorType(`PPTX modern comment text anchor shape was not found: ${shapeId}`);
  if (matches.length > 1) throw new ErrorType(`PPTX modern comment text anchor shape is ambiguous: ${shapeId}`);
  if (!matches[0].textBody) throw new ErrorType(`PPTX modern comment text anchor shape ${shapeId} has no text body`);
  return matches[0];
}

function textAnchorMatches(elements: readonly PresentationDrawing[], contextLength: number, contextHash: number) {
  return allSlideElements(elements).filter((element) => {
    if (!element.textBody) return false;
    const text = officeArtPlainText(element);
    return (contextLength === 0 || text.length === contextLength) && officeArtTextHash(text) === contextHash;
  });
}

function officeArtPlainText(element: PresentationDrawing) {
  const paragraphs = element?.textBody?.paragraphs ?? [];
  if (paragraphs.length === 0) return '';
  return `${paragraphs.map(({ runs = [], text = '' }) => runs.length > 0
    ? runs.map((run) => run.break ? '\v' : run.text ?? '').join('')
    : text).join('\r')}\r`;
}

function officeArtTextHash(value: string) {
  let hash = 0;
  for (let index = 0; index < value.length; index += 1) {
    hash = (Math.imul(hash, 33) + value.charCodeAt(index)) >>> 0;
  }
  return hash;
}

function textRangeInteger(value: string | undefined, label: string) {
  const text = nonemptyString(value, label);
  if (!/^(?:0|[1-9]\d*)$/u.test(text) || Number(text) > 2_147_483_647) {
    throw new Error(`PPTX ${label} must be a non-negative 32-bit integer`);
  }
  return Number(text);
}

function textRangeCommandInteger(value: number | undefined, label: string) {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value > 2_147_483_647) {
    throw new TypeError(`PPTX ${label} must be a non-negative 32-bit integer`);
  }
  return value;
}

function assertTextAnchorRange(start: number, length: number, textLength: number, ErrorType = Error) {
  if (start > textLength || length > textLength - start) {
    throw new ErrorType(`PPTX modern comment text anchor range ${start}:${length} exceeds text length ${textLength}`);
  }
}

function drawingElementId(value: string | undefined, label: string, ErrorType = Error) {
  const text = nonemptyString(value, label);
  if (!/^\d+$/u.test(text) || Number(text) > UINT32_MAX) {
    throw new ErrorType(`PPTX ${label} is not an ST_DrawingElementId`);
  }
  return text;
}

function unsignedInteger(value: string | undefined, label: string): number {
  const text = nonemptyString(value, label);
  if (!/^\d+$/u.test(text) || Number(text) > UINT32_MAX) {
    throw new Error(`PPTX ${label} is not an unsigned integer`);
  }
  return Number(text);
}

function requiredTextAttribute(node: OoxmlXmlElement, name: string, label: string): string {
  return nonemptyString(attribute(node, name), label);
}

function parsedCoordinate(value: unknown, label: string) {
  const text = nonemptyString(value, label).trim();
  if (/^[+-]?\d+$/u.test(text)) return coordinate(Number(text), label, Error);
  const number = parsePptxUniversalMeasure(text);
  if (number === undefined) throw new Error(`PPTX ${label} is not a representable ST_Coordinate: ${value}`);
  return number;
}

function coordinate(value: number, label: string, ErrorType = TypeError) {
  if (!Number.isSafeInteger(value)) throw new ErrorType(`PPTX ${label} must be a safe integer coordinate`);
  if (value < COORDINATE_MIN || value > COORDINATE_MAX) {
    throw new ErrorType(`PPTX ${label} is outside the ST_Coordinate range`);
  }
  return value;
}

function nonemptyString(value: unknown, label: string) {
  const result = string(value, label);
  if (!result) throw new TypeError(`PPTX ${label} must not be empty`);
  return result;
}

function string(value: unknown, label: string) {
  if (typeof value !== 'string') throw new TypeError(`PPTX ${label} must be a string`);
  return value;
}

function insertBeforeNamedChildren(parent: OoxmlXmlElement, child: OoxmlXmlElement, names: string[]) {
  const index = parent.children.findIndex((candidate) => candidate.kind === 'element' && names.includes(candidate.name.localName));
  parent.children.splice(index < 0 ? parent.children.length : index, 0, child);
}

function removeNode(parent: OoxmlXmlElement | undefined, target: OoxmlXmlElement | undefined) {
  if (!parent || !target) return;
  const index = parent.children.indexOf(target);
  if (index >= 0) parent.children.splice(index, 1);
}

function root(document: OoxmlXmlDocument | undefined) {
  return document?.children.find((node): node is OoxmlXmlElement => node.kind === 'element');
}

function elementChildren(node: OoxmlXmlElement | undefined, localName?: string) {
  const children = node?.children?.filter((child): child is OoxmlXmlElement => child.kind === 'element') ?? [];
  return localName ? children.filter(({ name }) => name.localName === localName) : children;
}

function elementChildrenInNamespace(node: OoxmlXmlElement | undefined, localName: string, namespaceUri: string) {
  return elementChildren(node, localName).filter(({ name }) => name.namespaceUri === namespaceUri);
}

function firstChild(node: OoxmlXmlElement | undefined, localName: string | undefined) {
  return elementChildren(node, localName)[0];
}

function firstChildInNamespace(node: OoxmlXmlElement | undefined, localName: string, namespaceUri: string) {
  return elementChildrenInNamespace(node, localName, namespaceUri)[0];
}

function descendantsInNamespace(node: OoxmlXmlElement | undefined, localName: string, namespaceUri: string): OoxmlXmlElement[] {
  return elementChildren(node).flatMap((child: OoxmlXmlElement) => [
    ...(child.name.localName === localName && child.name.namespaceUri === namespaceUri ? [child] : []),
    ...descendantsInNamespace(child, localName, namespaceUri),
  ]);
}

function attribute(node: OoxmlXmlElement | undefined, localName: string | undefined) {
  return node?.attributes.find(({ name }) => name.localName === localName && !name.namespaceUri.includes('/relationships'))?.value;
}

function relationshipAttribute(node: OoxmlXmlElement, localName: string) {
  return node?.attributes.find(({ name }) => name.localName === localName && name.namespaceUri.includes('/relationships'))?.value;
}
