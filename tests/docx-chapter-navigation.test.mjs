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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { chapterMoves } from '../dist/tree/node_modules/@mokrew/docx-shared/dist/chapter-move.js';
import { replaceBookmarkTarget, targetsBookmark, wordFieldTarget } from '../dist/tree/node_modules/@mokrew/docx-shared/dist/bookmark-fields.js';
import { prepareDocxBlockMove } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/engine/docxRuntime/editor/blockStructure.js';

const paragraph = (id, outlineLevel) => ({ type: 'paragraph', id, outlineLevel, meta: { nodeId: id } });
const structure = () => ({ blocks: [
  paragraph('A', 0), paragraph('Body'), paragraph('Child', 1),
  { type: 'table', meta: { nodeId: 'table' }, rows: [{ cells: [{ blocks: [paragraph('Cell')] }] }] },
  paragraph('B', 0), paragraph('C', 0), paragraph('D', 0),
], sections: [{ startBlockIndex: 0, endBlockIndex: 6 }, { startBlockIndex: 6, endBlockIndex: 7 }] });

test('heading drag, outline step and editor resolve the same chapter and write anchors', () => {
  const word = structure(), moves = chapterMoves(word);
  const command = { kind: 'word.moveChapter', sourceHeadingId: 'A', targetHeadingId: 'B', position: 'after' };
  assert.deepEqual(moves.adjacent('a', 1), command);
  assert.deepEqual(moves.plan('a', 'b', 'after').command, command);
  const result = prepareDocxBlockMove({ word }, { ...command, endBeforeId: 'Body', insertBeforeId: 'D' });
  assert.deepEqual(result.writeCommand, { ...command, endBeforeId: 'B', insertBeforeId: 'C' });
  assert.deepEqual(result.changedNodeIds, ['A', 'Body', 'Child', 'table']);
  const back = moves.adjacent('C', -1);
  assert.equal(back.targetHeadingId, 'B');
  assert.equal(back.position, 'before');
  assert.equal(prepareDocxBlockMove({ word }, back).writeCommand.endBeforeId, undefined);
  assert.equal(moves.adjacent('C', 1), undefined);
  for (const [id, destination, side] of [['A', 'Child', 'after'], ['A', 'B', 'before'], ['C', 'D', 'after'], ['B', 'B', 'before']]) {
    assert.ok(moves.plan(id, destination, side).error);
    assert.throws(() => prepareDocxBlockMove({ word }, { ...command, sourceHeadingId: id, targetHeadingId: destination, position: side }));
  }
});

test('the current AST can invalidate a move for a split marker or changed permissions', () => {
  const command = chapterMoves(structure()).adjacent('A', 1);
  for (const restriction of [
    { comments: [{ startParagraphId: 'Body', endParagraphId: 'Cell', referenceParagraphId: 'B' }] },
    { bookmarks: [{ startParagraphId: 'cell', endParagraphId: 'C' }] },
    { settings: { documentProtection: { enforcement: true } } }, { trackChanges: true },
  ]) {
    const word = { ...structure(), ...restriction };
    const moves = chapterMoves(word);
    assert.equal(moves.available('A'), false);
    assert.equal(moves.adjacent('A', 1), undefined);
    assert.throws(() => prepareDocxBlockMove({ word }, command));
  }
  const contained = { ...structure(), bookmarks: [{ startParagraphId: 'Body', endParagraphId: 'cell' }] };
  assert.deepEqual(chapterMoves(contained).adjacent('A', 1), command);
  const enclosed = { ...structure(), bookmarks: [{ startParagraphId: 'Child', endParagraphId: 'C' }] };
  assert.ok(chapterMoves(enclosed).plan('B', 'A', 'before').error);
});

test('bookmark impact and replacement share the same argument without rewriting display text or URLs', () => {
  for (const [input, expected] of [
    [' REF "水闸_1" \\h ', ' REF "分流_2" \\h '],
    ['PAGEREF 水闸_1\\p', 'PAGEREF 分流_2\\p'],
    ['NOTEREF 水闸_1 \\h', 'NOTEREF 分流_2 \\h'],
    ['GOTOBUTTON 水闸_1 "水闸_1"', 'GOTOBUTTON 分流_2 "水闸_1"'],
    ['TOC \\o "1-3" \\b 水闸_1', 'TOC \\o "1-3" \\b 分流_2'],
    ['HYPERLINK "https://example.invalid/水闸_1" \\l "水闸_1"', 'HYPERLINK "https://example.invalid/水闸_1" \\l "分流_2"'],
  ]) {
    assert.equal(targetsBookmark(input, '水闸_1'), true);
    assert.equal(replaceBookmarkTarget(input, name => name === '水闸_1' ? '分流_2' : undefined), expected);
  }
  assert.equal(targetsBookmark('Ref Item1', 'item1'), true);
  assert.equal(wordFieldTarget('SET Item1 "test"').variable, true);
  for (const input of ['ASK 水闸_1 "name"', 'SET 水闸_1 "text"', 'HYPERLINK "水闸_1"', 'MERGEFIELD 水闸_1', 'REF \\h']) {
    assert.equal(targetsBookmark(input, '水闸_1'), false);
    assert.equal(replaceBookmarkTarget(input, () => 'wrong'), input);
  }
});
