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
import { createWordDraft } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-draft.js';
import { createWordPastePlan } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/ui/word-paste-plan.js';

const selected = { paragraphId: 'p', startOffset: 1, endOffset: 2, expectedLength: 3 };
test('paste joins and splits the body in one transaction and locates the resulting caret', async () => {
  const join = { kind: 'word.joinParagraphs', paragraphId: 'p', nextParagraphId: 'q' };
  const plan = createWordPastePlan({ plain: '甲\n乙丙' }, { ...selected, joins: [join] }, [], { bookmarks: [] });
  const { native, caret, options } = await plan('plain');
  assert.equal(native.kind, 'document.batch');
  const [first, edit, split] = native.commands;
  assert.deepEqual(first, join);
  assert.deepEqual(edit, { kind: 'word.editTextSelection', paragraphId: 'p', startOffset: 1, endOffset: 2, text: '甲\n乙丙' });
  assert.equal(split.kind, 'word.splitAtSelection');
  assert.equal(split.startOffset, 2);
  assert.equal(split.endOffset, 3);
  assert.ok(split.newParagraphId);
  assert.deepEqual(caret, { paragraphId: split.newParagraphId, offset: 2 });
  assert.equal(options, false);
});

test('local paste keeps its AST owner, range and concurrency check', async () => {
  for (const [context, fields] of [
    [{ story: { target: { sectionId: 's', story: 'header', type: 'even' }, index: 2 } },
      { kind: 'word.editPageStory', sectionId: 's', story: 'header', type: 'even', paragraph: 2, action: 'editRange', expectedLength: 3 }],
    [{ note: { noteType: 'endnote', noteId: 'n', paragraph: 1 } },
      { kind: 'word.editNoteRange', noteType: 'endnote', noteId: 'n', paragraph: 1, expectedLength: 3 }],
    [{ box: { drawingId: 'd', index: 1 } }, { kind: 'word.editTextBoxParagraph', drawingId: 'd', paragraphIndex: 1 }],
  ]) {
    const plan = createWordPastePlan({ plain: 'ab' }, selected, [], { bookmarks: [], ...context });
    const { native, caret } = await plan('plain');
    assert.deepEqual(native, { paragraphId: 'p', startOffset: 1, endOffset: 2, text: 'ab', ...fields });
    assert.deepEqual(caret, { paragraphId: 'p', offset: 3 });
  }
  const plan = createWordPastePlan({ plain: 'ab' }, selected, [],
    { bookmarks: [], control: { type: 'rich-text', contentControlId: 'control' } });
  const { native } = await plan('plain');
  assert.equal(native.kind, 'word.updateContentControl');
  assert.equal(native.contentControlId, 'control');
  assert.equal(native.range.text, 'ab');
  assert.equal(native.range.startOffset, 1);
});

function draftHarness(failAt) {
  const calls = [];
  const app = { language: 'en', api: async (key, args) => {
    calls.push([key, args]);
    if (key === failAt) throw Error(key);
    if (key === 'document.mode') return { revision: 7 };
    if (key === 'document.preview') return { content: { word: { blocks: [{ id: 'first' }] } } };
  } };
  const options = { scope: { workspace: 'local' }, names: new Set(['Document1.docx', 'Document3.docx']),
    initialText: '初始正文', wordTemplate: 'memo', open: async (name, args) => {
      calls.push([name, args]);
      return { id: 'draft', name };
    } };
  return { app, options, calls };
}

test('a new template draft uses the first free name and submits one revision-bound edit', async () => {
  const { app, options, calls } = draftHarness();
  assert.deepEqual(await createWordDraft(app, options), { id: 'draft', name: 'Document2.docx' });
  assert.deepEqual(calls.map(([key]) => key), ['Document2.docx', 'document.mode', 'document.preview', 'document.command']);
  assert.deepEqual(calls[0][1], { workspace: 'local', editor: true, newWordDraft: 'Document2.docx', wordTemplate: 'memo' });
  assert.equal(calls[2][1].revision, 7);
  assert.deepEqual(calls[3][1], { workspace: 'local', id: 'draft', revision: 7,
    command: { kind: 'document.batch', commands: [
      { kind: 'word.editTextSelection', paragraphId: 'first', startOffset: 0, endOffset: 0, text: options.initialText }
    ] } });
});

test('an unopened or empty draft never submits changes and a failed draft is discarded once', async () => {
  const { app, options, calls } = draftHarness();
  assert.equal(await createWordDraft(app, { ...options, open: async () => undefined }), undefined);
  assert.equal(calls.length, 0);
  await createWordDraft(app, { ...options, initialText: '' });
  assert.deepEqual(calls.map(([key]) => key), ['Document2.docx', 'document.mode']);
  for (const fail of ['document.mode', 'document.preview', 'document.command']) {
    const h = draftHarness(fail);
    await assert.rejects(createWordDraft(h.app, h.options), { message: fail });
    assert.deepEqual(h.calls.filter(([key]) => key === 'document.discard'),
      [['document.discard', { workspace: 'local', id: 'draft' }]]);
    assert.equal(h.calls.at(-1)[0], 'document.discard');
  }
});
