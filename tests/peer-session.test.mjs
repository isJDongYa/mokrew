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
import { mkdtempSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { entryName } from '../dist/tree/node_modules/@mokrew/contracts/dist/entries.js';

test('session search remains available on web and is isolated from shared workspace turns', async t => {
  const root = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-peer-session-')));
  const runtime = new RunningTree(join(root, 'state'));
  t.after(async () => {
    await runtime.close();
    rmSync(root, { recursive: true, force: true });
  });
  const other = await runtime.dispatch('workspace.add', { path: root });
  const current = await runtime.dispatch('session.new', { name: 'Current', permissionMode: 'read-only' });
  const target = await runtime.dispatch('session.new', { name: 'Private notes', workspace: other.id });
  assert.notEqual(current.workspaceId, target.workspaceId);
  assert.equal(entryName('peer'), undefined);
  const host = runtime.tree.startById('mokrew.root');
  const call = (source, action, args = {}) => host.dispatch(action, {
    session: current.id, clientEntry: source === 'peer' ? 'web' : 'peer', ...args,
  }, AbortSignal.timeout(15000), source);
  const visible = async source => (await call(source, 'tool.catalog')).map(tool => tool.name);
  const web = await visible('web');
  const shared = await visible('peer');
  for (const [name, input] of [
    ['session_tree', {}], ['session_search', { query: 'Private' }], ['session_read_turns', { session: target.id }],
  ]) {
    assert.ok(web.includes(name));
    assert.ok(!shared.includes(name));
    await assert.rejects(call('peer', 'tool.invoke', { name, input }), /工具不可用/);
  }
  const result = await call('web', 'tool.invoke', { name: 'session_search', input: { query: 'Private' } });
  assert.equal(result.value.sessions[0].id, target.id);
  assert.ok(shared.includes('file_read'));
});
