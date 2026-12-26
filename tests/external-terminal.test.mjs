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
import { execFileSync, spawn as startProcess } from 'node:child_process';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, unlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { spawn } from 'node-pty';
import headless from '@xterm/headless';
import { attachedOutput } from '../dist/tree/node_modules/@mokrew/growth.cli/dist/terminal-attach.js';
import { ConptyOutput } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/conpty-output.js';
import { TerminalSession } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/terminal-session.js';
import { ExternalTerminals } from '../dist/tree/node_modules/@mokrew/growth.terminals/dist/external-connection.js';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { describeTool, terminalShellStatus } from '../dist/tree/node_modules/@mokrew/workbench/dist/tool-ui.js';
import { say } from '../dist/tree/node_modules/@mokrew/workbench/dist/workbench-ui.js';

const cli = fileURLToPath(new URL('../dist/tree/cli.js', import.meta.url));
const app = { id: 'test', name: 'Test Terminal', path: cli, placements: ['window'] };

test('an external terminal displays the Agent heading once and preserves identical child output', async t => {
  const cwd = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-heading-')));
  t.after(() => rmSync(cwd, { recursive: true, force: true, maxRetries: 5 }));
  const marker = '\x1b]777;fixture;';
  let deliver;
  const pty = { cols: 80, rows: 24, onData(receive) { deliver = receive }, onExit() {}, write() {}, kill() {} };
  const session = new TerminalSession({ pty, marker, run: () => () => {} },
    { shell: { path: 'fixture' } }, {}, undefined, cwd, { presentation: 'external' }, () => {}, path => path);
  t.after(() => session.release());
  deliver(marker + 'cwd;' + cwd + '\x07');
  const chunks = [];
  const source = 'echo example';
  const expected = '[Agent] $ ' + source;
  const run = session.startRun({}, cwd, source, {
    write: chunk => chunks.push(chunk), finish() {
      const bytes = Buffer.concat(chunks);
      return { text: bytes.toString(), bytes: bytes.length };
    },
  }, { readOnly: false });
  const runner = fileURLToPath(new URL('../dist/tree/node_modules/@mokrew/sand.process/dist/terminal-command.js', import.meta.url));
  const ticket = join(cwd, 'job.json');
  writeFileSync(ticket, JSON.stringify({ cwd, marker, id: run.id, inherit: true, env: {}, path: process.execPath,
    args: ['-e', 'process.stdout.write(' + JSON.stringify(expected) + ')'] }));
  const stream = execFileSync(process.execPath, [runner, ticket], { cwd, encoding: 'utf8' });
  // ConPTY can paint ordinary runner text after OSC start. The runner must
  // leave the entire heading to the display and send only framed child data.
  assert.equal(stream, marker + 'start;' + run.id + '\x07' + expected + marker + 'exit;' + run.id + ';0;\x07');
  for (let offset = 0; offset < stream.length; offset += 13) deliver(stream.slice(offset, offset + 13));
  const result = await session.runResult(run.id, 2000, t.signal);
  assert.equal(result.text, expected);
  assert.equal(result.summary.bytes, Buffer.byteLength(expected));
  assert.equal((await session.text(true, 24)).trim(), expected + '\n' + expected);
});

test('a ConPTY exit fence captures the final repaint without consuming input, and times out if unacknowledged', async t => {
  const cwd = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-drain-')));
  t.after(() => rmSync(cwd, { recursive: true, force: true, maxRetries: 5 }));
  const runner = fileURLToPath(new URL('../dist/tree/node_modules/@mokrew/sand.process/dist/terminal-command.js', import.meta.url));
  const marker = '\x1b]777;fixture;';
  for (const acknowledge of [true, false]) {
    const ticket = join(cwd, 'job-' + acknowledge + '.json');
    const fence = ticket + '.drain';
    let deliver;
    const pty = { cols: 80, rows: 24, onData(receive) { deliver = receive }, onExit() {}, write() { assert.fail('unexpected input') }, kill() {} };
    const session = new TerminalSession({ pty, marker, run: () => () => { if (acknowledge) unlinkSync(fence) } },
      { shell: { path: 'fixture' } }, {}, undefined, cwd, { presentation: 'background' }, () => {}, path => path);
    t.after(() => session.release());
    deliver(marker + 'cwd;' + cwd + '\x07');
    const chunks = [];
    const run = session.startRun({}, cwd, 'echo short', {
      write: chunk => chunks.push(chunk), finish() {
        const bytes = Buffer.concat(chunks);
        return { text: bytes.toString(), bytes: bytes.length };
      },
    }, { readOnly: false });
    writeFileSync(fence, '');
    writeFileSync(ticket, JSON.stringify({ cwd, marker, id: run.id, inherit: true, env: {}, path: process.execPath, args: ['-e', ''] }));
    const child = startProcess(process.execPath, [runner, ticket], { cwd });
    t.after(() => { if (child.exitCode === null) child.kill() });
    let stream = '';
    const closed = new Promise((resolve, reject) => { child.once('close', resolve); child.once('error', reject) });
    child.stdout.setEncoding('utf8').on('data', data => { stream += data });
    const drain = marker + 'drain;' + run.id + '\x07';
    await until(() => stream.includes(drain), 'command drain marker');
    assert.ok(stream.endsWith(drain));
    deliver(stream.slice(0,-1));
    assert.ok(existsSync(fence), 'partial frames cannot acknowledge a command');
    deliver('\x07short\r\n');
    assert.equal(await closed, 0);
    const end = stream.slice(stream.indexOf(drain) + drain.length);
    assert.equal(end, marker + (acknowledge ? 'exit;' + run.id + ';0;' : 'drain-timeout;' + run.id) + '\x07');
    deliver(end + 'next prompt');
    const result = await session.runResult(run.id, 3000, t.signal);
    assert.equal(result.value.status, acknowledge ? 'exited' : 'uncertain');
    assert.equal(result.ok, acknowledge);
    assert.match(result.text, /short/u);
    assert.doesNotMatch(result.text, /next prompt/u);
  }
});

test('an attached CLI retains raw keys across fragmented ConPTY mode changes and preserves other VT', () => {
  const content = '\x1b[?1004h\x1b[32mhello\x1b[0m';
  const data = '\x1b[?9001h' + content + '\x1b[?9001l';
  let offset = 0;
  let text = '';
  for (let end = 1; end <= data.length; end++) {
    const frame = attachedOutput({ active: true, data: data.slice(0, end), offset: 0 }, offset, true);
    text += frame.text;
    offset = frame.offset;
  }
  assert.equal(text, content);
  assert.equal(offset, data.length);
  assert.equal(attachedOutput({ active: true, data, offset: 0 }, 0, false).text, data);
});

test('ConPTY command text joins soft wraps after repaints while preserving hard lines and Unicode', async t => {
  const display = new headless.Terminal({ cols: 12, rows: 4, allowProposedApi: true });
  t.after(() => display.dispose());
  display.write('private history\r\n'.repeat(5));
  const chunks = [];
  const output = new ConptyOutput(display, text => chunks.push(text));
  const line = 'abcdefghijkZ';
  const next = '0123456789AB';
  // A bottom-margin scroll followed by CUP and the repeated last cell
  // marks a soft wrap. Split both control sequences and text across writes.
  const repaint = '\r\n\x1b[3;12H';
  const vt = line + (repaint + 'Z' + next + repaint + 'B' + line).repeat(1200)
    + '\r\n\r\n\x1b[35m中文\x1b[0m\r\nend';
  for (let i = 0; i < vt.length; i += 17) output.write(vt.slice(i, i + 17));
  await new Promise(done => output.finish(done));
  assert.ok(chunks.length > 1, 'scrollback streams to the resource before completion');
  assert.equal(chunks.join(''), line + (next + line).repeat(1200) + '\n\n中文\nend');
});

test('ConPTY captures trailing spaces, split Unicode and content below a moved cursor across resizes', async t => {
  const display = new headless.Terminal({ cols: 20, rows: 6, allowProposedApi: true });
  t.after(() => display.dispose());
  const chunks = [];
  const output = new ConptyOutput(display, text => chunks.push(text));
  const text = '中文 👩‍💻 e\u0301  '.repeat(900);
  for (let i = 0; i < text.length; i += 19) output.write(text.slice(i, i + 19));
  output.resize(8, 4);
  output.write('  \r\nnext  ');
  output.resize(40, 8);
  output.write('\r\nend   \x1b[A');
  await new Promise(done => output.finish(done));
  assert.equal(chunks.join(''), text + '  \nnext  \nend   ');
});

test('terminal Ctrl+C recognizes signed and unsigned Windows exits without cancelling handled keystrokes', async t => {
  const cwd = realpathSync(tmpdir());
  const marker = '\x1b]777;fixture;';
  let deliver;
  const pty = { cols: 80, rows: 24, onData(receive) { deliver = receive }, onExit() {}, write() {}, kill() {} };
  const session = new TerminalSession({ pty, marker, run: () => () => {} },
    { shell: { path: 'fixture' } }, {}, undefined, cwd, { presentation: 'external' }, () => {}, path => path);
  t.after(() => session.release());
  const frame = text => deliver(marker + text + '\x07');
  for (const [code, input, expected] of [
    [3221225786, '\x03', 'interrupted'], [-1073741510, '\x03', 'interrupted'],
    [0, '\x03', 'exited'], [1, '\x03', 'exited'], [130, 'x', 'exited'],
  ]) {
    frame('cwd;' + cwd);
    const run = session.startRun({}, cwd, 'test', { finish: () => ({ text: '', bytes: 0 }) }, { readOnly: true });
    frame('start;' + run.id);
    session.write(input);
    frame('exit;' + run.id + ';' + code + ';');
    const { summary } = await session.runResult(run.id, 2000, t.signal);
    assert.equal(summary.status, expected);
    assert.equal(summary.code, code);
  }
});

test('terminal shutdown waits for the real PTY exit and final capture past the escalation deadline', async t => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const cwd = realpathSync(tmpdir());
  const marker = '\x1b]777;fixture;';
  const events = [];
  let deliver, exit;
  const pty = {
    cols: 80, rows: 24, onData(receive) { deliver = receive }, onExit(report) { exit = report },
    kill(signal) { events.push(signal ?? 'release') },
  };
  const session = new TerminalSession({ pty, marker, run: () => () => {}, dispose: () => events.push('dispose') },
    { shell: { path: 'fixture' } }, {}, undefined, cwd, { presentation: 'external' }, () => {}, path => path);
  deliver(marker + 'cwd;' + cwd + '\x07');
  const run = session.startRun({}, cwd, 'test', {
    write() {}, finish() { events.push('finish'); return { text: '', bytes: 0 } },
  }, { readOnly: true });
  deliver(marker + 'start;' + run.id + '\x07');
  const closed = session.shutdown().then(() => events.push('closed'));
  t.mock.timers.tick(1500);
  await Promise.resolve();
  assert.deepEqual(events, process.platform === 'win32' ? ['release'] : ['release', 'SIGKILL']);
  t.mock.timers.reset();
  exit({ exitCode: 1 });
  await closed;
  assert.ok(events.includes('dispose'));
  assert.ok(events.includes('finish'));
  assert.equal(events.at(-1), 'closed');
});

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
    const root = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-attach-')));
    const windows = process.platform === 'win32';
    const probe = join(root, 'title.mjs');
    // A Windows console can consume OSC 0 itself. Observe the title written by
    // the real attach process before ConPTY handles it, without changing the VT.
    if (windows) writeFileSync(probe, `
      import { appendFileSync } from 'node:fs';
      const write = process.stdout.write.bind(process.stdout);
      process.stdout.write = (chunk, ...rest) => {
        if (typeof chunk === 'string' && chunk.startsWith('\\x1b]0;')) appendFileSync(process.env.MOKREW_TITLE_LOG, chunk);
        return write(chunk, ...rest);
      };
    `);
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
        const titles = join(root, 'titles-' + clients.length);
        const monitor = windows ? ['--import', pathToFileURL(probe).href] : [];
        const pty = spawn(process.execPath, [...monitor, cli, '--terminal-attach', launch.ticket], {
          name: 'xterm-256color', cols: 98, rows: 32, cwd: project,
          env: { ...process.env, MOKREW_TITLE_LOG: titles, MOKREW_DATA_DIR: launch.directory, TERM: 'xterm-256color' },
        });
        const client = { pty, text: '', title: launch.title, titles };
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
    await until(async () => (await read()).cwd === cwd, 'new canonical working directory');
    const title = (await read()).title;
    assert.ok(title.endsWith(' · ' + cwd), title);
    await until(() => {
      const output = windows && existsSync(initial.titles) ? readFileSync(initial.titles, 'utf8') : initial.text;
      return output.includes('\x1b]0;' + title + '\x07');
    }, 'new window title emitted by the attached CLI');
    assert.equal((await read()).status, 'idle', 'a completed directory change releases the prompt');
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
