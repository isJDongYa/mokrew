// @ts-nocheck
import { createNodeMeta } from '@mokrew/document/metadata/metadata';
import { findParagraph } from './documentTree.js';

export function applyDocxBookmarkCommand(ast, command) {
  const inserting = command.kind === 'word.insertBookmark';
  if (!inserting && command.kind !== 'word.deleteBookmark') return;
  const bookmarks = ast.word.bookmarks;
  let before;
  let after;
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
  const id = (after ?? before).id;
  const nodeId = `docx:bookmark:${id}`;
  const bookmarkList = Object.freeze(inserting ? [...bookmarks, after] : bookmarks.filter(bookmark => bookmark !== before));
  const meta = ast.meta.dirtyState === 'modified' ? ast.meta : createNodeMeta({ ...ast.meta, dirtyState: 'modified' });
  return Object.freeze({
    ast: Object.freeze({
      ...ast, meta,
      word: Object.freeze({ ...ast.word, bookmarks: bookmarkList }),
      projectionWord: Object.freeze({ ...ast.projectionWord, bookmarks: bookmarkList }),
      bookmarkEdits: Object.freeze([...ast.bookmarkEdits, Object.freeze(edit)]),
      dirtyNodeIds: Object.freeze([...new Set([...ast.dirtyNodeIds, nodeId])]),
    }),
    changed: true,
    changedNodeIds: Object.freeze([nodeId]),
    structuralChanges: Object.freeze([Object.freeze({ kind: inserting ? 'insert' : 'delete', nodeId, before, after })]),
    inverse: Object.freeze(inserting ? { kind: 'word.deleteBookmark', bookmarkId: id }
      : { kind: 'word.insertBookmark', ...before, bookmarkId: id }),
  });
}

function endpoint(ast, id, offset) {
  if (typeof id !== 'string') throw new TypeError('DOCX bookmark requires a paragraph identity');
  const target = findParagraph(ast.word.blocks, id);
  if (!target) throw new Error(`DOCX bookmark paragraph was not found: ${id}`);
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > target.paragraph.text.length) {
    throw new RangeError('DOCX bookmark offset is outside the paragraph');
  }
  return { id: target.paragraph.id, offset, order: paragraphOrder(ast.word.blocks, target.paragraph) };
}

function paragraphOrder(blocks, target) {
  let seen = 0;
  function find(items) {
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
