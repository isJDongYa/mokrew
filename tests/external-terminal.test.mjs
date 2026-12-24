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
import { mkdirSync, mkdtempSync, realpathSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { fileURLToPath } from 'node:url';
import { spawn } from 'node-pty';
import { ExternalTerminals } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/external-connection.js';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { describeTool, terminalShellStatus } from '../dist/tree/node_modules/@mokrew/workbench/dist/tool-ui.js';
import { say } from '../dist/tree/node_modules/@mokrew/workbench/dist/workbench-ui.js';

const cli = fileURLToPath(new URL('../dist/tree/cli.js', import.meta.url));
const app = { id: 'test', name: 'Test Terminal', path: cli, placements: ['window'] };

test('external terminal cards distinguish shell, window and command status after the terminal is gone', () => {
  const tr = (key, args) => say('zh-CN', key, args);
  const value = { presentation: 'external', active: true, attached: false, status: 'running', number: 3 };
  assert.equal(terminalShellStatus(value, tr), '窗口未接入 · 运行中');
  assert.equal(terminalShellStatus({ ...value, attached: true, status: 'busy' }, tr), '窗口已接入 · 使用中');
  assert.equal(terminalShellStatus({ ...value, active: false, status: 'exited' }, tr), 'Shell 已退出');
  assert.equal(terminalShellStatus({ ...value, presentation: 'dock', status: 'closed' }, tr), '终端已关闭');
  assert.equal(terminalShellStatus({ ...value, presentation: 'window' }, tr), tr('running'));
  const describe = (name, input, value) => describeTool(undefined, { id: 'owner' },
    { name, state: 'done', input, result: { ok: true, value } }, tr);
  const control = describe('external_terminal_control', { id: 'hidden', action: 'close' }, { ...value, status: 'closed' });
  assert.equal(control.target, '终端 3');
  assert.equal(control.title, '关闭终端');
  assert.equal(control.statusText, '终端已关闭');
  const command = describe('external_terminal_read', { runId: 'job' }, { number: 3, status: 'exited', code: 0 });
  assert.equal(command.statusText, tr('terminalExitStatus', { code: 0 }));
});

test('a shell exiting during launch cancels the ticket without waiting for the attachment deadline',
  { timeout: 3000 }, async () => {
    let released = 0;
    let ticket;
    const terminal = { id: 'terminal', active: true, exitWaiters: new Set(), location: { connectionId: 'grant' } };
    const external = new ExternalTerminals({
      terminalApplications: () => [app],
      async launchExternalTerminal(_application, launch) {
        ticket = launch.ticket;
        setImmediate(() => {
          terminal.active = false;
          for (const wake of terminal.exitWaiters) wake();
        });
        return () => { released++ };
      },
    }, { read: () => ({ settings: { runtime: { externalTerminal: { id: 'grant', application: app.id, path: app.path } } } }) },
    () => {});
    await assert.rejects(external.open(terminal, external.connection, 'window', new AbortController().signal), /终端进程已结束/u);
    assert.equal(terminal.exitWaiters.size, 0);
    assert.equal(released, 1);
    assert.throws(() => external.attach(ticket), /凭证无效/u);
  });

async function until(check, description) {
  const end = Date.now() + 10_000;
  do {
    if (await check()) return;
    await delay(40);
  } while (Date.now() < end);
  assert.fail('Timed out waiting for ' + description);
}

test('external terminal clients exit cleanly while reconnect preserves the owner, shell, cwd and job',
  { timeout: 120_000 }, async t => {
    const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-attach-')));
    const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    const project = join(root, 'project');
    mkdirSync(join(project, 'logs'), { recursive: true });
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
    const clients = [];
    let host;
    t.after(async () => {
      for (const client of clients) if (!client.exit) client.pty.kill();
      try { await host?.close() } finally {
        if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
        else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
        rmSync(root, { recursive: true, force: true });
      }
    });
    host = await Host.open(join(root, 'state'));
    const api = (name, args) => host.runtime.dispatch(name, args, AbortSignal.timeout(25_000), 'desktop');
    const workspace = await api('workspace.add', { path: project });
    const chat = name => api('session.new', { workspace: workspace.id, name, permissionMode: 'full' });
    const session = (await chat('External')).id;
    const other = (await chat('Other')).id;
    const { external } = host.runtime.tree.startById('mokrew.terminals');
    // Replace only the native window launcher. The CLI, local transport and shell all run for real.
    external.bridge = {
      terminalApplications: () => [app],
      async launchExternalTerminal(_app, launch) {
        const pty = spawn(process.execPath, [cli, '--terminal-attach', launch.ticket], {
          name: 'xterm-256color', cols: 98, rows: 32, cwd: project,
          env: { ...process.env, MOKREW_DATA_DIR: launch.directory, TERM: 'xterm-256color' },
        });
        const client = { pty, text: '', title: launch.title };
        clients.push(client);
        pty.onData(data => { client.text += data });
        pty.onExit(event => { client.exit = event });
        return () => { client.released = true };
      },
    };
    await api('terminal.external.status');
    const connect = async () => {
      const { pending } = await api('terminal.external.request', { session, application: 'test' });
      assert.equal(pending.source, 'user');
      return (await api('terminal.external.resolve', { id: pending.id, allow: true })).connection.id;
    };
    const exited = async client => {
      await until(() => client.exit, 'terminal attach process to exit');
      assert.equal(client.exit.exitCode, 0, client.text);
      assert.equal(client.released, true);
    };
    const invoke = (name, input, owner = session) => api('tool.invoke', { session: owner, name: 'external_terminal_' + name, input });
    let connectionId = await connect();
    const first = (await invoke('open', { connectionId })).value;
    const { id } = first;
    const read = () => api('terminal.read', { session, id });
    const control = action => invoke('control', { connectionId, id, action });
    const initial = clients[0];
    assert.equal(first.number, 1);
    assert.equal(initial.title, first.title);
    assert.equal((await api('terminal.start', { session })).number, 1);
    const second = (await invoke('open', { connectionId })).value;
    assert.equal(second.number, 2);
    assert.notEqual(second.title, first.title);
    assert.deepEqual((await invoke('list', {}, other)).value.terminals, []);
    await assert.rejects(invoke('read', { id, connectionId }, other), /不属于/u);
    const closed = await invoke('control', { connectionId, id: second.id, action: 'close' });
    assert.equal(closed.value.status, 'closed');
    assert.equal(closed.value.active, false);
    await exited(clients[1]);
    await until(async () => (await read()).status === 'idle', 'first prompt');
    initial.pty.write('cd logs\r');
    const cwd = join(project, 'logs');
    await until(async () => (await read()).cwd === cwd && initial.text.includes((await read()).title), 'new window title');
    const job = await invoke('run', { connectionId, id, command: 'node -e "setTimeout(() => {}, 60000)"', waitMs: 200 });
    const { runId } = job.value;
    assert.ok(runId);
    initial.pty.write('\x1d');
    await exited(initial);
    const detached = (await invoke('list', {})).value.terminals[0];
    assert.equal(detached.attached, false);
    assert.equal(detached.active, true);
    assert.equal(detached.runId, runId);
    await assert.rejects(invoke('run', { connectionId, id, command: 'echo should-not-run' }), /请先重新接入/u);
    const restored = (await control('reattach')).value;
    assert.equal(restored.attached, true);
    assert.equal(restored.pid, first.pid);
    assert.equal(restored.number, first.number);
    assert.equal(restored.cwd, cwd);
    assert.equal(restored.runId, runId);
    await api('terminal.external.disconnect');
    await exited(clients[2]);
    const old = connectionId;
    connectionId = await connect();
    await assert.rejects(invoke('read', { id, connectionId: old }), /连接已改变/u);
    assert.equal((await read()).attached, false);
    assert.equal((await control('reattach')).value.runId, runId);
    await control('interrupt');
    await until(async () => (await read()).status === 'idle', 'interrupted job');
    clients[3].pty.write('exit\r');
    await exited(clients[3]);
    assert.equal((await read()).status, 'exited');
    await assert.rejects(control('reattach'), /终端进程已结束.*新建终端/u);
    assert.equal(clients.length, 4);
  });
