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
import { omitUndefined, optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { LegacyAuthor, PresentationEdit, PresentationSlide, PresentationSnapshot } from '../presentationTypes.js';
import { createNodeMeta } from '@mokrew/document/metadata/metadata';

const KINDS = new Set([
  'presentation.addComment',
  'presentation.updateComment',
  'presentation.deleteComment',
  'presentation.updateCommentAuthor',
  'presentation.restoreLegacyCommentSnapshot',
]);

export function editPptxAstLegacyComment(ast: PresentationSnapshot, command: PresentationEdit, options = {}) {
  if (!KINDS.has(command.kind)) return undefined;
  if (command.kind === 'presentation.restoreLegacyCommentSnapshot') return restoreComment(ast, command);
  if (command.kind === 'presentation.updateCommentAuthor') return updateAuthor(ast, command);
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  const slide = itemAt(ast.presentation.slides, slideIndex);
  if (command.kind === 'presentation.addComment') return addComment(ast, command, options, slideIndex, slide);
  return editComment(ast, command, slideIndex, slide);
}

function addComment(ast: PresentationSnapshot, command: PresentationEdit, options: { clock?: { now(): Date } }, slideIndex: number, slide: PresentationSlide) {
  const text = nonemptyText(command.text, 'comment text');
  const x = nonnegativeInteger(command.x, 'comment x');
  const y = nonnegativeInteger(command.y, 'comment y');
  const name = nonemptyText(command.authorName, 'comment author name');
  const initials = nonemptyText(command.authorInitials, 'comment author initials');
  const createdAt = timestamp(command.createdAt, options.clock);
  const currentAuthors = ast.presentation.commentAuthors;
  const existingAuthor = currentAuthors.find((author) => author.name === name && author.initials === initials);
  const authorId = existingAuthor?.id ?? allocateAuthorId(ast);
  const index = nextCommentIndex(ast, existingAuthor, authorId);
  const nodeId = `pptx:comment:${slide.id}:${authorId}:${index}`;
  const author: LegacyAuthor = existingAuthor
    ? Object.freeze({ ...existingAuthor, lastIndex: index, meta: dirtyMeta(existingAuthor.meta) })
    : Object.freeze({
      id: authorId, name, initials, lastIndex: index,
      meta: createdMeta(`pptx:comment-author:${authorId}`),
    });
  const authors = existingAuthor
    ? currentAuthors.map((candidate) => candidate.id === authorId ? author : candidate)
    : [...currentAuthors, author];
  const comment = Object.freeze({
    id: index,
    index,
    authorId,
    authorName: name,
    authorInitials: initials,
    ...(author.userId === undefined ? {} : { authorUserId: author.userId }),
    ...(author.providerId === undefined ? {} : { authorProviderId: author.providerId }),
    createdAt,
    text,
    position: Object.freeze({ x, y }),
    meta: createdMeta(nodeId),
  });
  const slides = replaceSlide(ast.presentation.slides, slideIndex, Object.freeze({
    ...slide,
    comments: Object.freeze([...slide.comments, comment]),
    meta: dirtyMeta(slide.meta),
  }));
  const edit = Object.freeze({ ...command, createdAt, nativeIdentity: Object.freeze({ authorId, index }) });
  const next = changeAst(ast, slides, authors, edit, [
    nodeId,
    `pptx:comment-author:${authorId}`,
  ]);
  return changeResult(next, 'insert', nodeId,
    snapshotInverse(ast, slide, edit));
}

function editComment(ast: PresentationSnapshot, command: PresentationEdit, slideIndex: number, slide: PresentationSlide) {
  const commentId = nonemptyText(command.commentId, 'commentId');
  const positions = slide.comments.flatMap(({ id, authorId }, index: number) =>
    id === commentId && (command.authorId === undefined || command.authorId === authorId) ? [index] : []);
  if (positions.length !== 1) throw new Error(`PPTX comment was not found or is ambiguous: ${commentId}`);
  const position = positions[0];
  const previous = position === undefined ? undefined : slide.comments[position];
  if (position === undefined || !previous) throw new Error('Missing PPTX comment: ' + commentId);
  let comments: PresentationSlide['comments'][number][];
  let inverse: ReturnType<typeof snapshotInverse> | PresentationEdit;
  let edit = Object.freeze(omitUndefined({ ...command, authorId: previous.authorId }));
  if (command.kind === 'presentation.deleteComment') {
    comments = slide.comments.filter((_: unknown, index: number) => index !== position);
    inverse = snapshotInverse(ast, slide, command);
  } else {
    const touchesText = command.text !== undefined;
    const touchesPosition = command.x !== undefined || command.y !== undefined;
    const touchesDate = command.createdAt !== undefined;
    if (!touchesText && !touchesPosition && !touchesDate) {
      throw new TypeError('PPTX comment update must change text, position, or createdAt');
    }
    if ((command.x === undefined) !== (command.y === undefined)) {
      throw new TypeError('PPTX comment position update requires both x and y');
    }
    const text = touchesText ? string(command.text, 'text') : previous.text;
    const currentPosition = touchesPosition
      ? Object.freeze({
        x: nonnegativeInteger(command.x, 'comment x'),
        y: nonnegativeInteger(command.y, 'comment y'),
      })
      : previous.position;
    const createdAt = touchesDate ? timestamp(command.createdAt) : previous.createdAt;
    if (text === previous.text && JSON.stringify(currentPosition) === JSON.stringify(previous.position)
      && createdAt === previous.createdAt) return noChange(ast);
    const updated = Object.freeze(omitUndefined({
      ...previous, text, position: currentPosition, createdAt, meta: dirtyMeta(previous.meta),
    }));
    comments = [...slide.comments];
    comments[position] = updated;
    edit = Object.freeze({ ...edit, ...(touchesDate ? { ...optionalField('createdAt', createdAt) } : {}) });
    inverse = Object.freeze({
      kind: 'presentation.updateComment', slideId: slide.id, commentId, ...optionalField('authorId', previous.authorId),
      ...(touchesText ? { text: previous.text } : {}),
      ...(touchesPosition ? { ...optionalField('x', previous.position?.x), ...optionalField('y', previous.position?.y) } : {}),
      ...(touchesDate ? { ...optionalField('createdAt', previous.createdAt) } : {}),
    });
  }
  const slides = replaceSlide(ast.presentation.slides, slideIndex, Object.freeze({
    ...slide, comments: Object.freeze(comments), meta: dirtyMeta(slide.meta),
  }));
  const nodeId = previous.meta.nodeId;
  const next = changeAst(ast, slides, ast.presentation.commentAuthors, edit, [nodeId]);
  return changeResult(next, command.kind === 'presentation.deleteComment' ? 'delete' : 'replace', nodeId, inverse);
}

function updateAuthor(ast: PresentationSnapshot, command: PresentationEdit) {
  const authorId = nonemptyText(command.authorId, 'authorId');
  const name = nonemptyText(command.name, 'comment author name');
  const initials = nonemptyText(command.initials, 'comment author initials');
  const position = ast.presentation.commentAuthors.findIndex(({ id }) => id === authorId);
  const previous = ast.presentation.commentAuthors[position];
  if (!previous) throw new Error(`PPTX comment author was not found: ${authorId}`);
  const hasUserId = command.userId !== undefined;
  const hasProviderId = command.providerId !== undefined;
  if (hasUserId !== hasProviderId) {
    throw new TypeError('PPTX legacy comment author presence requires both userId and providerId');
  }
  if (hasUserId && ((command.userId === null) !== (command.providerId === null))) {
    throw new TypeError('PPTX legacy comment author presence userId and providerId must both be null when clearing');
  }
  const author = { ...previous, name, initials };
  if (hasUserId && command.userId === null) {
    delete author.userId;
    delete author.providerId;
  } else if (hasUserId) {
    author.userId = nonemptyText(command.userId, 'comment author presence userId');
    author.providerId = nonemptyText(command.providerId, 'comment author presence providerId');
  }
  if (sameAuthor(previous, author)) return noChange(ast);
  author.meta = dirtyMeta(previous.meta);
  const authors = [...ast.presentation.commentAuthors];
  authors[position] = Object.freeze(author);
  const slides = ast.presentation.slides.map((slide) => {
    const comments = slide.comments.map((comment) => comment.authorId === authorId
      ? Object.freeze(omitUndefined({
        ...comment,
        authorName: author.name,
        authorInitials: author.initials,
        authorUserId: author.userId,
        authorProviderId: author.providerId,
        meta: dirtyMeta(comment.meta),
      }))
      : comment);
    return comments.some((comment, index: number) => comment !== slide.comments[index])
      ? Object.freeze({ ...slide, comments: Object.freeze(comments), meta: dirtyMeta(slide.meta) })
      : slide;
  });
  const nodeId = `pptx:comment-author:${authorId}`;
  const next = changeAst(ast, slides, authors, command, [nodeId]);
  return changeResult(next, 'replace', nodeId, {
    kind: command.kind, authorId,
    ...optionalField('name', previous.name), ...optionalField('initials', previous.initials),
    ...(hasUserId ? { userId: previous.userId ?? null, providerId: previous.providerId ?? null } : {}),
  });
}

function restoreComment(ast: PresentationSnapshot, command: PresentationEdit) {
  const slideIndex = ast.presentation.slides.findIndex(({ id }) => id === command.slideId);
  if (slideIndex < 0) throw new Error(`PPTX slide was not found: ${command.slideId}`);
  if (!isList(command.comments) || !isList(command.commentAuthors) || 'authors' in command.commentAuthors
    || !isList(command.commentEdits)
    || ast.commentEdits.length !== command.expectedEditCount) {
    throw new TypeError('PPTX legacy comment snapshot is invalid or stale');
  }
  const slide = itemAt(ast.presentation.slides, slideIndex);
  const slides = replaceSlide(ast.presentation.slides, slideIndex, Object.freeze({
    ...slide, comments: command.comments, meta: dirtyMeta(slide.meta),
  }));
  const rootMeta = dirtyMeta(ast.meta);
  const next = Object.freeze({
    ...ast,
    meta: rootMeta,
    presentation: Object.freeze({
      ...ast.presentation,
      slides,
      commentAuthors: command.commentAuthors,
      meta: rootMeta,
    }),
    commentEdits: command.commentEdits,
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, `pptx:slide:${slide.id}`])]),
  });
  return changeResult(next, 'restore', `pptx:slide:${slide.id}`, command.redo);
}

function snapshotInverse(ast: PresentationSnapshot, slide: PresentationSlide, redo: PresentationEdit) {
  return Object.freeze({
    kind: 'presentation.restoreLegacyCommentSnapshot',
    slideId: slide.id,
    comments: slide.comments,
    commentAuthors: ast.presentation.commentAuthors,
    commentEdits: ast.commentEdits,
    expectedEditCount: ast.commentEdits.length + 1,
    redo,
  });
}

function changeAst(ast: PresentationSnapshot, slides: readonly PresentationSlide[], authors: readonly LegacyAuthor[], edit: PresentationEdit, nodeIds: string[]) {
  const rootMeta = dirtyMeta(ast.meta);
  return Object.freeze({
    ...ast,
    meta: rootMeta,
    presentation: Object.freeze({
      ...ast.presentation,
      meta: rootMeta,
      slides: Object.freeze(slides),
      commentAuthors: Object.freeze(authors),
    }),
    dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, ...nodeIds])]),
    commentEdits: Object.freeze([...ast.commentEdits, Object.freeze({ ...edit })]),
  });
}

function changeResult(ast: PresentationSnapshot, kind: string, nodeId: string, inverse: PresentationEdit | undefined) {
  return Object.freeze({
    ast,
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind, nodeId })]),
    ...optionalField('inverse', Object.freeze(inverse)),
  });
}

function allocateAuthorId(ast: PresentationSnapshot) {
  const declared = new Set(ast.presentation.commentAuthors.map(({ id }) => id));
  const referenced = new Set(ast.presentation.slides.flatMap((slide) => slide.comments.map(({ authorId }) => authorId)));
  if (declared.size === 0 && referenced.size > 0) {
    return [...referenced].sort((left, right) => Number(left) - Number(right))[0] ?? '0';
  }
  let id = 0;
  while (declared.has(String(id)) || referenced.has(String(id))) id += 1;
  return String(id);
}

function nextCommentIndex(ast: PresentationSnapshot, author: LegacyAuthor | undefined, authorId: string) {
  const values = [author?.lastIndex, ...ast.presentation.slides.flatMap((slide) => slide.comments
    .filter((comment) => comment.authorId === authorId)
    .map((comment) => comment.index ?? comment.id))]
    .map(Number)
    .filter((value) => Number.isSafeInteger(value) && value >= 0);
  return String(Math.max(0, ...values) + 1);
}

function timestamp(value: string | undefined, clock?: { now(): Date } | undefined) {
  const candidate = value === undefined ? clock?.now?.() : new Date(nonemptyText(value, 'comment createdAt'));
  if (!(candidate instanceof Date) || !Number.isFinite(candidate.valueOf())) {
    throw new TypeError('PPTX comment createdAt must be a valid date-time');
  }
  return candidate.toISOString();
}

function sameAuthor(left: LegacyAuthor, right: LegacyAuthor) {
  return left.name === right.name && left.initials === right.initials
    && left.userId === right.userId && left.providerId === right.providerId;
}

function nonemptyText(value: string | null | undefined, name: string) {
  if (typeof value !== 'string' || value.length === 0) throw new TypeError(`PPTX ${name} must be non-empty text`);
  return value;
}

function string(value: string | undefined, name: string) {
  if (typeof value !== 'string') throw new TypeError(`PPTX ${name} must be text`);
  return value;
}

function nonnegativeInteger(value: number | undefined, name: string) {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) throw new TypeError(`PPTX ${name} must be a nonnegative integer`);
  return value;
}

function replaceSlide(slides: readonly PresentationSlide[], index: number, slide: PresentationSlide) {
  const output = [...slides];
  output[index] = slide;
  return Object.freeze(output);
}

function createdMeta(nodeId: string) {
  return createNodeMeta({ nodeId, dirtyState: 'created', extensionSlots: [] });
}

function dirtyMeta(meta: ReturnType<typeof createNodeMeta>) {
  if (meta?.dirtyState === 'created' || meta?.dirtyState === 'modified') return meta;
  return createNodeMeta({ ...meta, dirtyState: 'modified' });
}

function noChange(ast: PresentationSnapshot) {
  return Object.freeze({ ast, changed: false, changedNodeIds: Object.freeze([]) });
}
