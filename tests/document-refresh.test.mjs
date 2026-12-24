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
import { documentRefresh } from '../dist/tree/node_modules/@mokrew/growth.documents/dist/ui/document-refresh.js';

test('an agent commit during status reading is observed once after the old reply', async () => {
  const reply = Promise.withResolvers();
  const events = [], reads = [];
  let revision = 1;
  const view = documentRefresh(() => true, async source => {
    const observed = revision;
    if (observed === 1) await reply.promise;
    reads.push([source, observed]);
  }, run => events.push(run));
  const first = view.request();
  revision = 2;
  await view.request();
  revision = 3;
  await view.request();
  assert.deepEqual(reads, []);
  reply.resolve();
  await first;
  assert.deepEqual(reads, [[false, 1]]);
  assert.equal(events.length, 1);
  await events.shift()();
  assert.deepEqual(reads, [[false, 1], [false, 3]]);
  assert.equal(events.length, 0);
});

test('a source check survives refreshes during initial mounting and painting', async () => {
  let busy = true;
  const checks = [];
  const view = documentRefresh(() => !busy, async source => { checks.push(source); }, assert.fail);
  await view.request();
  await view.request(true);
  await view.request();
  await view.resume();
  assert.deepEqual(checks, []);
  busy = false;
  await view.resume();
  await view.resume();
  assert.deepEqual(checks, [true]);
  await view.request();
  assert.deepEqual(checks, [true, false]);
});

test('a pending update waits for a draft to close without polling or replacing the draft', async () => {
  let draft = false;
  const events = [], reads = [];
  const view = documentRefresh(source => source || !draft, async source => {
    reads.push(source);
    if (source) await view.request();
  }, run => events.push(run));
  draft = true;
  await view.request();
  await view.request(true);
  assert.equal(events.length, 1);
  await events.shift()();
  assert.deepEqual(reads, [true]);
  assert.equal(events.length, 0);
  draft = false;
  await view.resume();
  assert.deepEqual(reads, [true, false]);
});

test('a failed read reports the failure and retains the next disk event', async () => {
  const events = [], reads = [];
  const view = documentRefresh(() => true, async source => {
    reads.push(source);
    if (source) return;
    await view.request(true);
    await view.request();
    throw new Error('status unavailable');
  }, run => events.push(run));
  await assert.rejects(view.request(), /status unavailable/);
  await events.shift()();
  assert.deepEqual(reads, [false, true]);
  assert.equal(events.length, 0);
});

test('disposing a tab prevents delivery after an in-flight read', async () => {
  let disposed = false;
  const events = [], reads = [];
  const view = documentRefresh(() => !disposed, async source => {
    reads.push(source);
    await view.request(true);
    disposed = true;
  }, run => events.push(run));
  await view.request();
  await events.shift()();
  assert.deepEqual(reads, [false]);
  assert.equal(events.length, 0);
});
