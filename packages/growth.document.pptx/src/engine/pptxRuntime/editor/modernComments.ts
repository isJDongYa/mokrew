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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { randomUUID } from 'node:crypto';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import {
  PPTX_MODERN_AUTHORS_RELATIONSHIP,
  PPTX_MODERN_COMMENTS_RELATIONSHIP,
  allocatePptxModernCommentPath,
  assertPptxModernCommentReplyFields,
  normalizePptxModernCommentAuthor,
  normalizePptxModernCommentContent,
  normalizePptxModernCommentThread,
  normalizePptxModernCommentUpdate,
  pptxModernCommentCommands,
  pptxModernCommentId,
  pptxModernCommentReactionType,
  pptxModernCommentTimestamp,
} from '../presentation/modernComments.js';
import { pptxSourceGraph } from '../ast/sourceGraph.js';
import { relationshipPart } from '../presentation/editorXmlSupport.js';

type Thread = PresentationSlide['modernComments'][number];
type Author = PresentationSnapshot['presentation']['modernCommentAuthors'][number];
type CommentClock = Parameters<typeof pptxModernCommentTimestamp>[1];
const empty = Object.freeze([]);

// Resolve by relationship type, including vendor paths. Reapply staged
// ownership changes so two unsaved slides cannot be assigned the same part.
function planModernCommentParts(ast: PresentationSnapshot, slide: PresentationSlide, threads: readonly { id?: string }[], nextAuthors: readonly { id: string }[]) {
  const main = ast.presentation.partPath;
  const graph = pptxSourceGraph(ast.source);
  const target = (owner: string, type: string) => graph.outgoing(owner).find(edge => edge.link.type === type)?.destination;
  let comments = slide.modernComments[0]?.partPath ?? target(slide.partPath, PPTX_MODERN_COMMENTS_RELATIONSHIP);
  let authors = target(main, PPTX_MODERN_AUTHORS_RELATIONSHIP);
  const occupied = new Map<string, boolean>();
  for (const prior of ast.modernCommentEdits) {
    const plan = prior.ownership;
    if (!plan) continue;
    occupied.set(plan.comments, !plan.removed);
    occupied.set(plan.authors, !plan.pruned);
    if (prior.slideId === slide.id) comments = plan.removed ? undefined : plan.comments;
    authors = plan.pruned ? undefined : plan.authors;
  }
  const paths = { has: (path: string) => occupied.get(path) ?? Boolean(graph.part(path)) };
  const removed = !threads.length, pruned = !nextAuthors.length;
  const parts = new Set<string>();
  const binding = (owner: string) => {
    parts.add('[Content_Types].xml');
    parts.add(relationshipPart(owner));
  };
  if (!comments || removed) {
    parts.add(slide.partPath);
    binding(slide.partPath);
  }
  comments ??= allocatePptxModernCommentPath(paths, main, 'comments');
  parts.add(comments);
  if (!authors || pruned) binding(main);
  authors ??= allocatePptxModernCommentPath(paths, main, 'authors');
  if (ast.presentation.modernCommentAuthors.length !== nextAuthors.length) parts.add(authors);
  return { ownership:Object.freeze({ comments, authors, removed, pruned }), parts:Object.freeze([...parts]) };
}

export function editPptxAstModernComment(ast: PresentationSnapshot, command: PresentationEdit, options: {clock?: CommentClock} = {}) {
  if (!command.kind || !pptxModernCommentCommands.has(command.kind)) return;
  const slides = ast.presentation.slides;
  const slideIndex = slides.findIndex(({ id }: { id: string }) => id === String(command.slideId));
  const slide = slides[slideIndex];
  if (!slide) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const threads = slide.modernComments.slice();
  const authors = ast.presentation.modernCommentAuthors;
  let result: ReturnType<typeof addThread> | ReturnType<typeof editThread>;
  if (command.kind === 'presentation.addModernComment') {
    result = addThread(ast, slide, command, options.clock);
    threads.push(result.change.node);
  } else {
    const commentId = pptxModernCommentId(command.commentId, 'modern comment id');
    const index = threads.findIndex(({ id }: { id: string }) => id === commentId);
    if (index === -1 || !threads[index]) throw new Error(`PPTX modern comment was not found: ${commentId}`);
    result = editThread(ast, slide, threads[index], command, options.clock);
    if (!result) return Object.freeze({ ast, changed: false, changedNodeIds: empty, structuralChanges: empty });
    if (result.thread) threads[index] = result.thread;
    else threads.splice(index, 1);
  }
  const changedSlide = Object.freeze({ ...slide, modernComments: Object.freeze(threads), meta: dirtyMeta(slide.meta) });
  const nextSlides = Object.freeze(slides.map((previous, index: number) => index === slideIndex ? changedSlide : previous));
  const addedAuthor = 'author' in result.change ? result.change.author : undefined;
  const nextAuthors = 'removeUnusedAuthors' in result && result.removeUnusedAuthors
    ? retainReferencedAuthors(authors, nextSlides)
    : addedAuthor && !authors.some(author => author === addedAuthor)
      ? Object.freeze([...authors, addedAuthor]) : authors;
  const { ownership, parts } = planModernCommentParts(ast, slide, threads, nextAuthors);
  const rootMeta = dirtyMeta(ast.meta);
  const changedNodeIds = Object.freeze([result.nodeId]);
  return Object.freeze({
    ast: Object.freeze({
      ...ast,
      meta: rootMeta,
      presentation: Object.freeze({ ...ast.presentation, meta: rootMeta, slides: nextSlides, modernCommentAuthors: nextAuthors }),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...changedNodeIds])]),
      modernCommentEdits: Object.freeze([...ast.modernCommentEdits, Object.freeze({ slideId: slide.id, ...result.change, ownership })]),
    }),
    changed: true,
    changedNodeIds,
    changedParts: parts,
    structuralChanges: Object.freeze([Object.freeze({ kind: result.operation, nodeId: result.nodeId })]),
    reportChangedParts: true,
  });
}

function addThread(ast: PresentationSnapshot, slide: PresentationSlide, command: PresentationEdit, clock: CommentClock) {
  const author = resolveAuthor(ast, command);
  const id = newId();
  const nodeId = `pptx:modern-comment:${slide.id}:${id}`;
  const node = Object.freeze({
    ...commentNode(id, nodeId, author, normalizePptxModernCommentContent(command, clock)),
    ...normalizePptxModernCommentThread(command, slide),
    kind: 'modern',
    title: '',
    assignedAuthorIds: empty,
    assignedAuthors: empty,
    completionPercent: 0,
    replies: empty,
    ...optionalField('partPath', slide.modernComments[0]?.partPath),
  });
  return { change: { kind: 'insertThread' as const, node, author }, nodeId, operation: 'insert' };
}

function editThread(ast: PresentationSnapshot, slide: PresentationSlide, thread: Thread, command: PresentationEdit, clock: CommentClock) {
  const target: {commentId:string; replyId?:string} = { commentId: thread.id };
  if (command.kind === 'presentation.replyModernComment') {
    assertPptxModernCommentReplyFields(command);
    const author = resolveAuthor(ast, command);
    const id = newId();
    const nodeId = `pptx:modern-reply:${slide.id}:${id}`;
    const node = commentNode(id, nodeId, author, normalizePptxModernCommentContent(command, clock, true));
    return {
      thread: withReplies(thread, [...thread.replies, node]),
      change: { kind: 'insertReply' as const, ...target, node, author },
      nodeId,
      operation: 'insert',
    };
  }

  const replyId = command.replyId === undefined ? undefined : pptxModernCommentId(command.replyId, 'modern comment reply id');
  const replyIndex = replyId === undefined ? -1 : thread.replies.findIndex(({ id }: { id: string }) => id === replyId);
  if (replyId !== undefined && replyIndex === -1) throw new Error(`PPTX modern comment reply was not found: ${replyId}`);
  const node = replyIndex === -1 ? thread : thread.replies[replyIndex];
  if (!node) throw new Error('PPTX modern comment node is missing');
  const nodeId = node.meta.nodeId;
  if (replyId !== undefined) target.replyId = replyId;

  if (command.kind === 'presentation.deleteModernComment') {
    if (replyId !== undefined) assertPptxModernCommentReplyFields(command);
    return {
      thread: replyIndex === -1 ? undefined : withReplies(thread, thread.replies.filter((_, index) => index !== replyIndex)),
      change: { kind: 'delete' as const, ...target },
      nodeId,
      operation: 'delete',
      removeUnusedAuthors: true,
    };
  }

  const authors = ast.presentation.modernCommentAuthors;
  type Comment = Thread | Thread['replies'][number];
  let updated: { -readonly [K in keyof Comment]: Comment[K] };
  type CommentEdit = PresentationSnapshot['modernCommentEdits'][number];
  type Update<T> = T extends {kind: 'insertReaction'} ? Omit<T,'slideId' | 'author'> & {author: Author}
    : T extends {kind: 'update' | 'deleteReaction'} ? Omit<T,'slideId'> : never;
  let change: Update<CommentEdit>;
  if (command.kind === 'presentation.updateModernComment') {
    if (replyId !== undefined) assertPptxModernCommentReplyFields(command);
    const fields = normalizePptxModernCommentUpdate(command, slide, authors);
    const existing: Partial<typeof fields> = node;
    const same = (key: keyof typeof fields) => JSON.stringify(existing[key]) === JSON.stringify(fields[key]);
    const fieldNames = ['text', 'status', 'createdAt', 'position', 'anchor', 'title', 'startDate', 'dueDate', 'assignedAuthorIds', 'completionPercent'] as const;
    if (fieldNames.every(key => !Object.hasOwn(fields, key) || same(key))) return;
    updated = omitUndefined({ ...node, ...fields, ...(fields.assignedAuthorIds ? {
      assignedAuthors: Object.freeze(fields.assignedAuthorIds.map(id => authors.find(author => author.id === id))),
    } : {}) });
    change = { kind: 'update' as const, ...target, fields };
  } else {
    const type = pptxModernCommentReactionType(command.reactionType);
    const reactions = node.reactions?.slice() ?? [];
    if (command.kind === 'presentation.addModernCommentReaction') {
      const author = resolveAuthor(ast, command);
      if (reactions.some(reaction => reaction.type === type && reaction.authorId === author.id)) {
        throw new Error(`PPTX modern comment author ${author.id} already reacted with ${type}`);
      }
      const reaction = Object.freeze({
        type, ...authorFields(author), createdAt: pptxModernCommentTimestamp(command.createdAt, clock),
      });
      const lastMatching = reactions.findLastIndex(reaction => reaction.type === type);
      reactions.splice(lastMatching === -1 ? reactions.length : lastMatching + 1, 0, reaction);
      change = { kind: 'insertReaction' as const, ...target, node: reaction, author };
    } else {
      const authorId = pptxModernCommentId(command.authorId, 'modern comment reaction author id');
      if (!authors.some(({ id }: { id: string }) => id === authorId)) throw new Error(`PPTX modern comment reaction references an unknown author: ${authorId}`);
      const index = reactions.findIndex(reaction => reaction.type === type && reaction.authorId === authorId);
      if (index === -1) throw new Error(`PPTX modern comment reaction was not found: ${type} by ${authorId}`);
      reactions.splice(0, reactions.length, ...reactions.filter(reaction => reaction.type !== type || reaction.authorId !== authorId));
      change = { kind: 'deleteReaction' as const, ...target, authorId, type };
    }
    updated = { ...node, reactions: Object.freeze(reactions) };
  }

  const next = Object.freeze({ ...updated, meta: dirtyMeta(node.meta) });
  return {
    thread: replyIndex === -1 ? Object.freeze({ ...next, replies: thread.replies }) : withReplies(thread, thread.replies.map((reply, index) => index === replyIndex ? next : reply)),
    change,
    nodeId,
    operation: 'replace',
    removeUnusedAuthors: change.kind === 'deleteReaction',
  };
}

function commentNode(id: string, nodeId: string, author: Author, content: ReturnType<typeof normalizePptxModernCommentContent>) {
  return Object.freeze({ id, ...authorFields(author), ...content, reactions: empty, meta: createdMeta(nodeId) });
}

function authorFields({ id, name, initials, userId, providerId }: Author) {
  return { authorId: id, authorName: name, ...(initials === undefined ? {} : { authorInitials: initials }),
    authorUserId: userId, authorProviderId: providerId };
}

function resolveAuthor(ast: PresentationSnapshot, command: PresentationEdit) {
  const values = normalizePptxModernCommentAuthor(command);
  const authors = ast.presentation.modernCommentAuthors;
  const existing = authors.find(({ userId, providerId }) => userId === values.userId && providerId === values.providerId);
  if (existing) return existing;
  const id = newId();
  return Object.freeze({ id, ...values, ...optionalField('partPath', authors[0]?.partPath), meta: createdMeta(`pptx:modern-comment-author:${id}`) });
}

function retainReferencedAuthors(authors: PresentationSnapshot['presentation']['modernCommentAuthors'], slides: readonly PresentationSlide[]) {
  const ids = new Set<string>();
  for (const { modernComments } of slides) {
    for (const thread of modernComments) {
      for (const authorId of thread.assignedAuthorIds ?? []) ids.add(authorId);
      for (const event of thread.taskHistory??[]) {
        for(const id of [event.authorId,event.assigneeId]) if(id) ids.add(id.toUpperCase());
      }
      for (const node of [thread, ...thread.replies]) {
        ids.add(node.authorId);
        for (const reaction of node.reactions ?? []) ids.add(reaction.authorId);
      }
    }
  }
  return Object.freeze(authors.filter(({ id }) => ids.has(id)));
}

function withReplies(thread: Thread, replies: Thread['replies']) {
  return Object.freeze({ ...thread, meta: dirtyMeta(thread.meta), replies: Object.freeze(replies) });
}

function newId() {
  return `{${randomUUID().toUpperCase()}}`;
}

function createdMeta(nodeId: string) {
  return createNodeMeta({ nodeId, dirtyState: 'created', extensionSlots: [] });
}

function dirtyMeta(meta: ReturnType<typeof createNodeMeta>) {
  return meta.dirtyState === 'clean' ? createNodeMeta({ ...meta, dirtyState: 'modified' }) : meta;
}
