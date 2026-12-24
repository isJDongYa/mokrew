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
import test from 'node:test';
import { readSlideSource } from '../dist/tree/node_modules/@mokrew/growth.document.pptx/dist/ui/slide-source-preview.js';
import { captureDocumentRevision } from '../dist/tree/node_modules/@mokrew/document/dist/ui/document-output.js';

const view = 'presentation-import-source';

test('page comparisons and image reads share one presentation snapshot until it is released', async () => {
  const events = [];
  const owner = new AbortController();
  async function read(fields) {
    events.push(fields);
    if (fields.dataBase64) return { content: { sourceToken: 'first' } };
    if (fields.resource) return { content: { mime: 'image/png', base64: 'AQI=' } };
    return { content: {} };
  }
  const source = await readSlideSource(read, 'source', { reviewComparison: true }, owner.signal);
  const thumbnail = new AbortController();
  assert.deepEqual(await source.resource(thumbnail.signal)('one'), { mime: 'image/png', base64: 'AQI=' });
  thumbnail.abort();
  await assert.rejects(source.resource(thumbnail.signal)('two'), { name: 'AbortError' });
  await source.compare(100, 'local', 'external');
  source.release();
  source.release();
  owner.abort();
  await assert.rejects(source.compare(200, 'local', 'external'), { name: 'AbortError' });
  assert.deepEqual(events, [
    { view, dataBase64: 'source', reviewComparison: true },
    { view, sourceToken: 'first', resource: 'one' },
    { view, sourceToken: 'first', reviewComparison: true, offset: 100, snapshot: 'local', baselineSnapshot: 'external' },
    { view, sourceToken: 'first', release: true },
  ]);
});

test('changing the master while the previous theme is loading releases the late result exactly once', async () => {
  const first = new AbortController();
  const second = new AbortController();
  const delayed = Promise.withResolvers();
  const released = [];
  async function read(fields) {
    if (fields.release) released.push(fields.sourceToken);
    if (fields.masterIndex === 0) return delayed.promise;
    return { content: { sourceToken: 'new' } };
  }
  const stale = readSlideSource(read, 'file', { designFor: 'page', masterIndex: 0 }, first.signal);
  first.abort();
  const current = await readSlideSource(read, 'file', { designFor: 'page', masterIndex: 1 }, second.signal);
  delayed.resolve({ content: { sourceToken: 'old' } });
  await assert.rejects(stale, { name: 'AbortError' });
  assert.deepEqual(released, ['old']);
  second.abort();
  current.release();
  assert.deepEqual(released, ['old', 'new']);
});

test('closing the dialog discards in-flight replies even if the reader ignores cancellation', async () => {
  const owner = new AbortController();
  const reply = Promise.withResolvers();
  const calls = [];
  async function read(fields) {
    calls.push(fields);
    if (fields.resource || fields.reviewComparison) return reply.promise;
    return { content: { sourceToken: 'import' } };
  }
  const source = await readSlideSource(read, 'file', { position: 1 }, owner.signal);
  const picture = source.resource(new AbortController().signal)('picture');
  const next = source.compare(100, 'one', 'two');
  owner.abort();
  reply.resolve({ content: { base64: 'late', comparison: {} } });
  await assert.rejects(picture, { name: 'AbortError' });
  await assert.rejects(next, { name: 'AbortError' });
  assert.deepEqual(calls.filter(item => item.release), [{ view, sourceToken: 'import', release: true }]);
  await assert.rejects(readSlideSource(read, 'another', {}, owner.signal), { name: 'AbortError' });
  assert.equal(calls.length, 4);
});

test('comparison checks the session and AST revisions separately and rejects superseded snapshots', async () => {
  const { signal } = new AbortController();
  const document = { id: 'slides', name: 'current.pptx', revision: 4, astRevision: 1 };
  const host = { document, signal, lifetime: signal };
  const version = captureDocumentRevision(host, 'changed');
  const compare = async (reply, revision = 1) => {
    const source = await readSlideSource(async () => ({
      document: reply, content: { sourceToken: 'test', revision },
    }), 'source', { reviewComparison: true }, signal);
    try { source.checkComparison(version.check, 'changed') }
    finally { source.release() }
  };
  await compare({ ...document });
  for (const change of [{ id: 'other' }, { revision: 3 }, { astRevision: 2 }, { astRevision: undefined }]) {
    await assert.rejects(compare({ ...document, ...change }), /changed/);
  }
  await assert.rejects(compare(document, 4), /changed/);
  host.document = { ...document, astRevision: 2 };
  await assert.rejects(compare(document), /changed/);
});
