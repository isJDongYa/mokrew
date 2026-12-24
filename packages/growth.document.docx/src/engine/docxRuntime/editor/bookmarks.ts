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
import type { WordDocumentEditCommand, WordSessionSnapshot } from '../wordTypes.js';
import { findParagraph } from '../ast/documentTree.js';

export function applyDocxBookmarkCommand(ast: WordSessionSnapshot, command: WordDocumentEditCommand) {
  const inserting = command.kind === 'word.insertBookmark';
  if (!inserting && command.kind !== 'word.deleteBookmark') return;
  const bookmarks = ast.word.bookmarks;
  let before: typeof bookmarks[number] | undefined;
  let after: { id:string; name:string; startParagraphId:string; startOffset:number; endParagraphId:string; endOffset:number } | undefined;
  let edit = command;
  if (inserting) {
    const name = typeof command.name === 'string' ? command.name.trim() : '';
    if (!/^[\p{L}_][\p{L}\p{N}_]{0,39}$/u.test(name)) throw new TypeError('DOCX bookmark name is invalid');
    if (bookmarks.some(bookmark => bookmark.name.toLowerCase() === name.toLowerCase())) {
      throw new Error(`DOCX bookmark name already exists: ${name}`);
    }
    let start = endpoint(ast, command.startParagraphId, command.startOffset);
    let end = endpoint(ast, command.endParagraphId, command.endOffset);
    if ((start.id === end.id && start.offset > end.offset) || start.order > end.order) [start, end] = [end, start];
    const used = new Set(bookmarks.map(bookmark => bookmark.id));
    let candidate = 0;
    while (used.has(String(candidate))) candidate += 1;
    const id = command.bookmarkId ?? String(candidate);
    if (typeof id !== 'string' || !/^\d+$/u.test(id) || Number(id) > 2_147_483_647 || used.has(id)) {
      throw new TypeError('DOCX bookmark id is invalid or already in use');
    }
    after = Object.freeze({
      id, name, startParagraphId: start.id, startOffset: start.offset, endParagraphId: end.id, endOffset: end.offset,
    });
    edit = { kind: command.kind, ...after, bookmarkId: id };
  } else {
    before = bookmarks.find(bookmark => bookmark.id === command.bookmarkId);
    if (!before?.endParagraphId) throw new Error(`DOCX bookmark range is incomplete or missing: ${command.bookmarkId}`);
  }
  const id = after?.id ?? before?.id;
  if (id===undefined) throw new Error('Missing DOCX bookmark id');
  const nodeId = `docx:bookmark:${id}`;
  return Object.freeze({
    ast,
    writeCommand: Object.freeze(edit),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind: inserting ? 'insert' : 'delete', nodeId, before, after })]),
    inverse: Object.freeze(inserting ? { kind: 'word.deleteBookmark', bookmarkId: id }
      : { kind: 'word.insertBookmark', ...before, bookmarkId: id }),
  });
}

function endpoint(ast: WordSessionSnapshot, id: string, offset: number) {
  if (typeof id !== 'string') throw new TypeError('DOCX bookmark requires a paragraph identity');
  const target = findParagraph(ast.word.blocks, id);
  if (!target) throw new Error(`DOCX bookmark paragraph was not found: ${id}`);
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > target.paragraph.text.length) {
    throw new RangeError('DOCX bookmark offset is outside the paragraph');
  }
  return { id: target.paragraph.id, offset, order: paragraphOrder(ast.word.blocks, target.paragraph) };
}

function paragraphOrder(blocks: WordSessionSnapshot['word']['blocks'], target: import('../ast/documentAst.js').DocxParagraph) {
  let seen = 0;
  function find(items: WordSessionSnapshot['word']['blocks']) {
    for (const block of items) {
      if (block.type === 'paragraph') {
        if (block === target) return true;
        seen += 1;
      } else if (block.type === 'table') {
        for (const row of block.rows) for (const cell of row.cells) {
          if (find(cell.blocks)) return true;
        }
      }
    }
    return false;
  }
  return find(blocks) ? seen : -1;
}
