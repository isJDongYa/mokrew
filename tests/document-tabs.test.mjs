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
import test from 'node:test';
import assert from 'node:assert/strict';
import { documentEditorFixture } from './document-editor-fixture.mjs';
import { tabKey } from '../dist/tree/node_modules/@mokrew/workbench/dist/workbench.js';

function tabs(t) {
  documentEditorFixture(t, { pdf: ['.pdf'] });
  return import('../dist/tree/node_modules/@mokrew/growth.web/dist/ui/editor-tabs.js');
}

const draft = (resource = 'draft') => ({
  type: 'document', resource, name: resource + '.docx', workspaceId: 'one', homeWorkspaceId: 'one',
});

test('restored documents use installed editors, retaining the session if a provider is missing', async t => {
  const { installedTab, documentForClose } = await tabs(t);
  const absent = [{ ...draft(), wordPinned: true }, { ...draft('slides'), name: 'slides.PPTX' }];
  const retained = structuredClone(absent);
  for (const [i, tab] of absent.entries()) {
    assert.equal(installedTab(tab, 'docx'), false);
    assert.equal(installedTab(tab, 'pptx'), false);
    const state = { format: ['docx', 'pptx'][i], dirty: true };
    assert.equal(await documentForClose(tab, true, async () => state), undefined);
    assert.equal(await documentForClose(tab, false, assert.fail), undefined);
  }
  assert.deepEqual(absent, retained);
  const status = { format: 'pdf', dirty: true };
  const pdf = { ...draft(), name: 'no-extension' };
  assert.equal(await documentForClose(pdf, true, async () => status), status);
  assert.equal(await documentForClose({ type: 'editor', name: 'note' }, true, assert.fail), undefined);
  await assert.rejects(documentForClose(pdf, true, async () => { throw new Error('offline') }), /offline/);
});

test('Save As keeps the same object for the title, tab list and active menu', async t => {
  const { moveDocumentTab } = await tabs(t);
  const tab = { ...draft(), wordPinned: true };
  const original = tabKey(tab);
  const editor = { files: [tab], activeFile: original };
  const position = new WeakMap([[tab, 'page 3']]);
  const saved = { name: 'report.docx', path: '/out/report.docx' };
  assert.equal(moveDocumentTab(editor, tab, saved), original);
  assert.equal(editor.files[0], tab);
  assert.equal(position.get(editor.files[0]), 'page 3');
  assert.equal(tab.name, saved.name);
  assert.equal(tab.path, saved.path);
  assert.equal(tab.localFile, undefined);
  assert.equal(editor.activeFile, tabKey(tab));
  assert.equal(tabKey(tab), original);
  assert.equal(tab.wordPinned, true);
});

test('moving local files follows the new key without activating a background tab or losing its owner', async t => {
  const { moveDocumentTab } = await tabs(t);
  for (const active of [false, true]) {
    for (const extension of ['.docx', '.pdf', '.xlsx', '.pptx']) {
      const file = 'book' + extension;
      const tab = { ...draft(), name: file, path: '/in/' + file, localFile: '/in/' + file };
      const oldKey = tabKey(tab);
      const other = draft('peer');
      const editor = { files: [tab, other], activeFile: active ? oldKey : tabKey(other) };
      const saved = { name: file, path: '/out/' + file };
      assert.equal(moveDocumentTab(editor, tab, saved), oldKey);
      assert.equal(tab.localFile, saved.path);
      assert.notEqual(tabKey(tab), oldKey);
      assert.equal(editor.activeFile, tabKey(active ? tab : other));
      assert.equal(tab.homeWorkspaceId, 'one');
      assert.deepEqual(other, draft('peer'));
    }
  }
});

function documents(names) {
  return names.map(id => ({ tab: draft(id), changed: true, doc: { id, revision: 1, dirty: true } }));
}

test('window exit waits for a pending write, even when the only pending change is a formula draft', async t => {
  const { finishDocumentExit } = await tabs(t);
  for (const dirty of [true, false]) {
    const [entry] = documents(['active']);
    entry.doc.dirty = dirty;
    const writing = Promise.withResolvers(), release = Promise.withResolvers();
    let state = entry.doc;
    const events = [];
    const result = finishDocumentExit([entry], () => true, async () => {
      events.push('status:' + state.revision);
      return state;
    }, async tab => {
      assert.equal(tab, entry.tab);
      events.push('input');
      writing.resolve();
      await release.promise;
      state = { ...state, revision: 2, dirty: false };
      events.push('disk');
      return true;
    });
    const done = result.then(value => { events.push('exit'); return value });
    await writing.promise;
    await new Promise(resolve => setImmediate(resolve));
    assert.deepEqual(events, ['status:1', 'input']);
    release.resolve();
    assert.equal(await done, true);
    assert.deepEqual(events, ['status:1', 'input', 'disk', 'status:2', 'exit']);
  }
});

test('a picker, a failed write, tab replacement or an intervening edit prevents exit', async t => {
  const { finishDocumentExit } = await tabs(t);
  const entries = documents(['active', 'background']);
  const status = async tab => entries.find(e => e.tab === tab).doc;
  const present = () => true;
  const written = [];
  assert.equal(await finishDocumentExit(entries, present, status, async tab => { written.push(tab); return false }), false);
  assert.deepEqual(written, [entries[0].tab]);
  await assert.rejects(finishDocumentExit(entries, present, status, async () => { throw new Error('write failed') }), /write failed/);
  assert.equal(await finishDocumentExit(entries, present, async tab => ({ ...await status(tab), revision: 2 }), assert.fail), false);
  assert.equal(await finishDocumentExit(entries, present, async tab => ({ ...await status(tab), id: 'replaced' }), assert.fail), false);
  let current = true;
  assert.equal(await finishDocumentExit(entries, () => current, status, async () => { current = false; return true }), false);
  const saved = new Set();
  assert.equal(await finishDocumentExit(entries, present, async tab => ({ ...await status(tab), dirty: !saved.has(tab) }), async tab => {
    saved.add(tab);
    if (tab === entries[1].tab) saved.delete(entries[0].tab);
    return true;
  }), false);
  assert.equal(await finishDocumentExit(entries, present, status), true);
});

test('a previously clean tab edited while another saves prevents exit', async t => {
  const { finishDocumentExit } = await tabs(t);
  const entries = documents(['active', 'background']);
  entries[1].changed = entries[1].doc.dirty = false;
  const writes = [];
  let edited = false;
  const result = await finishDocumentExit(entries, () => true, async tab => {
    const state = entries.find(e => e.tab === tab).doc;
    return edited ? { ...state, dirty: tab === entries[1].tab } : state;
  }, async tab => {
    writes.push(tab);
    edited = true;
    return true;
  });
  assert.equal(result, false);
  assert.deepEqual(writes, [entries[0].tab]);
});
