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
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import test from 'node:test';
import { PptxEditorUse, presentationClient } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/pptxEditorUse.js';

test('holding a presentation preserves synchronous results and releases pending operations on rejection', async () => {
  const owners = new PptxEditorUse();
  const client = presentationClient(randomUUID());
  await owners.acquire('doc', client, async () => {});
  const result = { pages: 3 };
  assert.equal(owners.hold({ id: 'doc' }, () => result), result);
  assert.throws(() => owners.hold({ id: 'doc' }, () => { throw new Error('edit') }), /edit/);
  const pending = Promise.withResolvers();
  const held = owners.hold({ id: 'doc' }, () => pending.promise);
  let released = 0;
  assert.equal(owners.detach('doc', client, () => released++), false);
  assert.equal(released, 0);
  pending.reject(new Error('preview'));
  await assert.rejects(held, /preview/);
  assert.equal(released, 1);
});

test('a failed second window does not cancel the final release, a successful one succeeds the original window', async () => {
  const owners = new PptxEditorUse();
  for (const value of [null, undefined, '', 'x', '-'.repeat(36)]) assert.throws(() => presentationClient(value));
  for (const fail of [true, false]) {
    const first = presentationClient(randomUUID()), second = presentationClient(randomUUID());
    const deferred = Promise.withResolvers();
    let released = 0;
    await owners.acquire('doc', first, async () => true);
    const pending = owners.acquire('doc', second, () => deferred.promise);
    assert.equal(owners.detach('doc', first, () => released++), false);
    assert.equal(released, 0);
    if (fail) {
      deferred.reject(new Error('preview failed'));
      await assert.rejects(pending, /preview failed/);
      assert.equal(released, 1);
      assert.equal(owners.detach('doc', second), false);
    } else {
      deferred.resolve('shown');
      assert.equal(await pending, 'shown');
      assert.equal(released, 0);
      assert.equal(owners.detach('doc', first), false);
      assert.equal(owners.detach('doc', second), true);
    }
    owners.forget('doc');
  }
});

test('discard while an editor is opening cannot attach an old result to a new binding', async () => {
  const owners = new PptxEditorUse();
  const deferred = Promise.withResolvers();
  const client = randomUUID();
  const pending = owners.acquire('doc', client, () => deferred.promise);
  owners.forget('doc');
  const replacement = randomUUID();
  await owners.acquire('doc', replacement, async () => 'current');
  deferred.resolve('prior');
  await assert.rejects(pending, /已经关闭/);
  assert.equal(owners.detach('doc', client), false);
  assert.equal(owners.detach('doc', replacement), true);
});

test('temporary presentation clients are returned on cancel, preview failure, duplicate and removal', async () => {
  const { presentationSources } = await import('../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/presentation-sources.js');
  const calls = [];
  const response = { id: 'source', revision: 4 };
  const pending = Promise.withResolvers();
  const app = { async api(action, args) {
    calls.push({ action, args });
    if (action === 'document.open') return args.path === 'late' ? pending.promise : response;
  } };
  const parent = new AbortController();
  const stopped = [];
  const dialog = { open: true, close() { this.open = false }, remove() { stopped.push('removed') } };
  const sources = presentationSources(app, { workspace: 'home' }, dialog, parent.signal, () => stopped.push('closed'));
  const released = () => calls.filter(c => c.action === 'document.releasePptxEditor').map(c => c.args.client);
  const opened = () => calls.filter(c => c.action === 'document.open').map(c => c.args.pptxEditorClient);
  await assert.rejects(sources.add('bad', async () => { throw new Error('preview') }), /preview/);
  await sources.add('open', async () => true);
  await sources.add('alias', async () => false);
  assert.deepEqual(released(), [opened()[0], opened()[2]]);
  sources.remove('source');
  assert.deepEqual(released(), [opened()[0], opened()[2], opened()[1]]);
  await sources.add('reopen', async () => true);
  const late = sources.add('late', async () => assert.fail('closed dialog enlisted a document'));
  parent.abort();
  assert.equal(dialog.open, false);
  assert.deepEqual(calls.find(c => c.action === 'document.cancelPptxOpen').args,
    { workspace: 'home', path: 'late', client: opened()[4] });
  pending.resolve(response);
  await assert.rejects(late, { name: 'AbortError' });
  dialog.onclose();
  assert.deepEqual(stopped, ['closed', 'removed']);
  assert.equal(new Set(opened()).size, 5);
  assert.deepEqual(released().sort(), opened().sort());
  for (const call of calls.filter(c => c.action === 'document.releasePptxEditor')) {
    assert.deepEqual(call.args, { ...response, workspace: 'home', client: presentationClient(call.args.client) });
  }
});

test('a late slide save only discards its own draft in its own workbench', async () => {
  const { slideDraftsFor } = await import('../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-text-drafts.js');
  const owner = {};
  const drafts = slideDraftsFor(owner);
  const edit = text => ({ documentId: 'one', key: 'one/shape', address: { slideId: '1', shapeId: '2' },
    draft: { paragraphs: [{ text }], selection: { start: 0, end: text.length } } });
  const old = edit('old');
  const current = edit('current');
  drafts.retain(old);
  drafts.retain({ ...old, documentId: 'two', key: 'two/shape' });
  drafts.retain(current);
  drafts.discard(old);
  assert.equal(slideDraftsFor(owner).get(old.key), current);
  assert.deepEqual(drafts.list('one'), [current]);
  assert.deepEqual(slideDraftsFor({}).list('one'), []);
  drafts.discard(current);
  assert.deepEqual(drafts.list('one'), []);
  assert.equal(drafts.list('two').length, 1);
});


test('a presentation retry verifies the source paragraphs, cell, edit locks and write ownership', async () => {
  const { createSlideTextRecovery } = await import('../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-text-recovery.js');
  const paragraphs = text => [{ runs: [{text}] }];
  const cell = {id: 'cell', textBody: {paragraphs: paragraphs('one')}};
  const table = {id: 'shape', rows: [{cells: [cell]}]};
  const presentation = {slides: [{id: 'page', elements: [{children: [table]}]}]};
  const cursor = {app: {}, presentation, editable: true};
  const host = {id: 'a', changed() {}};
  const recovery = createSlideTextRecovery(cursor, host);
  const address = {slideId: 'page', shapeId: 'shape', cellId: 'cell'};
  const initial = cell.textBody.paragraphs;
  const draft = {paragraphs: paragraphs('two'), selection: {start: 0, end: 3}};
  let target;
  const edit = recovery.options(address, initial, (_, source) => {
    target = source;
    throw new Error('write refused');
  });
  const pending = edit.commit(draft);
  assert.equal(recovery.pending, true);
  await Promise.all([assert.rejects(pending, /write refused/), assert.rejects(recovery.flush(false), /write refused/)]);
  assert.equal(recovery.pending, false);
  assert.equal(recovery.hasDraft, true);
  assert.equal(recovery.matches(presentation, target), true);
  table.locks = {noTextEdit: true};
  assert.equal(recovery.matches(presentation, target), false);
  delete table.locks;
  cell.textBody.paragraphs = paragraphs('external change');
  assert.equal(recovery.matches(presentation, target), false);
  assert.equal(recovery.options(address, cell.textBody.paragraphs).recovery, undefined);
  assert.equal(createSlideTextRecovery(cursor, {...host, id: 'b'}).hasDraft, false);
  cell.textBody.paragraphs = initial;
  const gate = Promise.withResolvers();
  const retry = recovery.options(address, initial, () => gate.promise);
  assert.equal(retry.recovery, draft);
  const old = retry.commit(draft);
  const flush = recovery.flush(true);
  const latest = {...draft, paragraphs: paragraphs('three')};
  retry.retainDraft(latest);
  gate.reject(new Error('stale write'));
  await assert.rejects(old, /stale write/);
  await flush;
  retry.onDiscard();
  const next = createSlideTextRecovery(cursor, host).options(address, initial, async () => {});
  assert.equal(next.recovery, latest);
  await next.commit(latest);
  assert.equal(recovery.hasDraft, false);
});

test('a table clear submits a single native edit batch and respects text locks', async () => {
  const { createSlideClipboardSelection } = await import('../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-clipboard-selection.js');
  const { selectedSlideTable } = await import('../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-table-selection.js');
  const table = {id: 'shape', type: 'table', columns: [{}, {}], rows: [{cells: [
    {id: 'first', row: 0, column: 0, text: 'alpha'}, {id: 'second', row: 0, column: 1, text: 'beta'},
  ]}]};
  const slide = {id: 'page', elements: [{type: 'group', children: [table]}]};
  assert.equal(selectedSlideTable(slide, ['shape']), table);
  assert.equal(selectedSlideTable(slide, ['shape', 'another']), undefined);
  const calls = [];
  const clipboard = createSlideClipboardSelection({
    app: {}, editable: true, currentSlide: () => slide, shapes: ['shape'],
    cell: 'first', cellEnd: 'second', edit: command => calls.push(command),
  });
  await clipboard.clearCells();
  assert.equal(calls.length, 1);
  assert.equal(calls[0].kind, 'document.batch');
  assert.deepEqual(calls[0].commands.map(c => c.cellId), ['first', 'second']);
  assert.ok(calls[0].commands.every(c => c.kind === 'presentation.setTableCellText' && c.slideId === 'page' && c.shapeId === 'shape'));
  table.locks = {noTextEdit: true};
  await clipboard.clearCells();
  assert.equal(calls.length, 1);
});
