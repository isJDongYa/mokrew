import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import test from 'node:test';
import { PptxEditorUse, presentationClient } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/pptxEditorUse.js';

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
