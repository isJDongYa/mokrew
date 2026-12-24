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
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { readActionReply } from '../dist/tree/node_modules/@mokrew/contracts/dist/action-results.js';
import { readSnapshot, readPartialSnapshot } from '../dist/tree/node_modules/@mokrew/workbench/dist/action-results.js';

test('web and terminal clients validate wire snapshots from a live runtime', async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-snapshot-'));
  const host = await Host.open(join(folder, 'data'));
  t.after(async () => { try { await host.close() } finally { rmSync(folder, { recursive: true, force: true }) } });
  const runtime = host.runtime;
  const workspace = runtime.snapshot().defaultWorkspaceId;
  const session = await runtime.dispatch('session.new', { name: 'Snapshot check', workspace });
  const result = await runtime.dispatch('runtime.snapshot', {}, undefined, 'web');
  const reply = readActionReply(JSON.parse(JSON.stringify({ result })));
  const value = readSnapshot(reply.result);
  assert.equal(value, reply.result);
  assert.equal(value.sessions.find(item => item.id === session.id).workspaceId, workspace);

  assert.ok(value.account);
  const { account, ...remote } = value;
  assert.equal(readSnapshot(remote), remote);
  assert.throws(() => readSnapshot({ ...remote, account: { ...account, state: 'bad' } }));
  const { sessions, ...update } = remote;
  assert.equal(readPartialSnapshot(update), update);
  assert.throws(() => readSnapshot(update));
  assert.throws(() => readPartialSnapshot({ ...update, sessions: null }));
  assert.throws(() => readSnapshot({ ...value, sessions: [{ ...sessions[0], turns: ['bad'] }] }));
  assert.throws(() => readSnapshot({ ...value, terminals: [{ id: 'invalid' }] }));
  assert.throws(() => readSnapshot({ ...value, fileRevisions: { ...value.fileRevisions, paths: { a: '1' } } }));
});
