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

test('the execution host advertises background terminals without GUI, rechecks PTY and shell availability', async t => {
  const root = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-headless-')));
  const saved = process.env.MOKREW_HEADLESS;
  process.env.MOKREW_HEADLESS = '1';
  const runtime = new RunningTree(join(root, 'state'));
  t.after(async () => {
    await runtime.close();
    if (saved === undefined) delete process.env.MOKREW_HEADLESS;
    else process.env.MOKREW_HEADLESS = saved;
    rmSync(root, { recursive: true, force: true });
  });
  const workspace = await runtime.dispatch('workspace.add', { path: root });
  const { id: session } = await runtime.dispatch('session.new', { workspace: workspace.id, permissionMode: 'full' });
  const api = (action, params, entry) => runtime.dispatch(action, { session, ...params }, AbortSignal.timeout(15000), entry);
  const catalog = async entry => new Map((await api('tool.catalog', {}, entry)).map(x => [x.name, x.parameters.properties]));
  const invoke = (name, input) => api('tool.invoke', { name: 'internal_terminal_' + name, input }, 'cli');
  for (const entry of ['cli', 'tui', 'web', 'desktop']) {
    const tools = await catalog(entry);
    const panel = entry === 'web' || entry === 'desktop';
    assert.equal('placement' in tools.get('internal_terminal_open'), panel);
    assert.equal(tools.get('internal_terminal_control').action.enum.includes('focus'), panel);
    assert.ok(![...tools.keys()].some(name => name.startsWith('computer_') || name.startsWith('internal_browser_')));
    assert.ok(tools.has('web_search') && tools.has('web_read') && tools.has('terminal_run'));
  }
  const { id, presentation } = (await invoke('open', {})).value;
  assert.equal(presentation, 'background');
  const result = await invoke('run', { id, command: 'echo mokrew-background', waitMs: 5000 });
  assert.equal(result.value.status, 'exited', JSON.stringify(result));
  assert.equal(result.value.code, 0, result.text);
  assert.match(result.text, /mokrew-background/u, JSON.stringify(result));
  await assert.rejects(invoke('control', { id, action: 'focus' }), /面板/u);
  await invoke('control', { id, action: 'close' });
  const terminals = runtime.tree.startById('mokrew.terminals');
  const processes = terminals.processes;
  terminals.processes = { ...processes, supportsPty: async () => false };
  const limited = await catalog('cli');
  assert.ok(limited.has('terminal_run') && ![...limited.keys()].some(name => name.includes('_terminal_')));
  await assert.rejects(invoke('open', {}), /无法使用/u);
  terminals.processes = processes;
  assert.ok((await catalog('tui')).has('internal_terminal_open'));
  terminals.environment = { shellPath: async () => undefined };
  const none = await catalog('web');
  assert.ok(!none.has('terminal_run') && !none.has('internal_terminal_open') && none.has('file_read'));
});
