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
import { EventEmitter } from 'node:events';
import { appendFileSync, cpSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PassThrough } from 'node:stream';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { runInNewContext } from 'node:vm';
import { spawn } from 'node-pty';
import { prepareTerminalRuntime } from '../scripts/package-runtime.mjs';
import { terminalWidthFixture } from '../scripts/terminal-width-fixture.mjs';
import { tuiScreen } from '../scripts/tui-screen.mjs';

test('a blank terminal distinguishes an early process failure from a startup timeout', { timeout: 3000 }, async t => {
  let reportExit;
  const screen = tuiScreen({
    onExit(callback) { reportExit = callback; return { dispose() {} } },
    onData() { return { dispose() {} } },
  }, 24, 4);
  t.after(() => screen.dispose());
  const ready = frame => frame.includes('F2');
  await assert.rejects(screen.wait(ready, 'startup', 10), /startup \(0 bytes, process active\)/);
  assert.equal(screen.exited, false);
  const waiting = screen.wait(ready, 'startup');
  reportExit({ exitCode: 17 });
  await assert.rejects(waiting, /startup \(0 bytes, exit 17/);
  assert.equal(screen.exited, true);
  await assert.rejects(screen.wait(ready, 'after exit'), /after exit \(0 bytes, exit 17/);
});

test('ConPTY repaint can omit cursor visibility, fragment a redraw and exit during the last parse', async t => {
  let write, exit;
  const screen = tuiScreen({
    onData(callback) { write = callback; return { dispose() {} } },
    onExit(callback) { exit = callback; return { dispose() {} } },
  }, 40, 5, { platform: 'win32' });
  t.after(() => screen.dispose());
  const ready = screen.wait(frame => frame.includes('F2 页面'), 'ready', 1000);
  write('\x1b[?1049h\x1b[?25lF2 ');
  write('页面\x1b[0m');
  await ready;
  const frames = [];
  const change = screen.wait(frame => {
    frames.push(frame.trim());
    return frame.includes('2/2');
  }, 'redraw', 1000);
  write('\x1b[H\x1b[2K2/2');
  write(' 全部\x1b[?2');
  write('5h');
  await change;
  assert.equal(frames.at(-1), '2/2 全部');
  const final = screen.wait(frame => frame.includes('last'), 'last', 1000);
  write('\r\nlast');
  exit({ exitCode: 17 });
  await final;
  await assert.rejects(screen.wait(() => false, 'terminated'), /exit 17/);
});

function preparedConpty(t) {
  const cwd = mkdtempSync(join(tmpdir(), 'mokrew-conpty-'));
  t.after(() => rmSync(cwd, { recursive: true, force: true, maxRetries: 5 }));
  const target = { platform: 'win32', arch: 'x64' };
  cpSync(new URL('../node_modules/node-pty/lib', import.meta.url), join(cwd, 'lib'), { recursive: true });
  prepareTerminalRuntime(cwd, target);
  return { cwd, target };
}

test('the shipped ConPTY agent releases both pipes and its worker after draining output', t => {
  const { cwd, target } = preparedConpty(t);
  const file = join(cwd, 'lib/windowsPtyAgent.js');
  const prepared = readFileSync(file, 'utf8');
  prepareTerminalRuntime(cwd, target);
  assert.equal(readFileSync(file, 'utf8'), prepared);
  const { WindowsPtyAgent } = createRequire(import.meta.url)(file);
  const releases = [];
  WindowsPtyAgent.prototype._cleanUpProcess.call({
    _inSocket: { destroy: () => releases.push('input') },
    _outSocket: { destroy: () => releases.push('output') },
    _conoutSocketWorker: { dispose: () => releases.push('worker') },
  });
  assert.deepEqual(releases, ['output', 'input', 'worker']);
  appendFileSync(file, '\n// upstream changed\n');
  assert.throws(() => prepareTerminalRuntime(cwd, target), /node-pty/);
});

test('ConPTY worker stops writing on peer FIN and keeps draining output until native shutdown', t => {
  const { cwd } = preparedConpty(t);
  const file = join(cwd, 'lib/worker/conoutSocketWorker.js');
  const consumer = new PassThrough();
  let source;
  const net = {
    Socket: class extends PassThrough {
      connect(_name, ready) { source = this; ready() }
    },
    createServer(connect) { connect(consumer); return { listen() {} } },
  };
  runInNewContext(readFileSync(file, 'utf8'), {
    exports: {},
    require(name) {
      if (name === 'net') return net;
      if (name === 'worker_threads') return { workerData: { conoutPipeName: 'pipe' }, parentPort: { postMessage() {} } };
      return createRequire(file)(name);
    },
  });
  assert.equal(consumer.readableFlowing, true, 'FIN must be observed even on a write-only relay');
  const chunks = [];
  consumer.on('data', data => chunks.push(data.toString()));
  source.write('before');
  // FIN precedes close. A final native write in this interval used to reach a
  // socket whose writable side had already shut down.
  consumer.emit('end');
  source.write('after');
  assert.deepEqual(chunks, ['before']);
  assert.equal(source.readableFlowing, true);
  const broken = Object.assign(new Error('peer closed'), { code: 'EPIPE' });
  assert.throws(() => consumer.emit('error', broken), broken);
  consumer.destroy();
  consumer.emit('error', broken);
  consumer.emit('error', Object.assign(new Error('reset'), { code: 'ECONNRESET' }));
  assert.throws(() => consumer.emit('error', new Error('unexpected')), /unexpected/);
  source.end();
});

test('ConPTY reports the real code once after both pipe close and native exit, in either order', async t => {
  const { cwd, target } = preparedConpty(t);
  prepareTerminalRuntime(cwd, target);
  const require = createRequire(import.meta.url);
  const module = require(join(cwd, 'lib/windowsPtyAgent.js'));
  const { WindowsPtyAgent } = module;
  const { WindowsTerminal } = require(join(cwd, 'lib/windowsTerminal.js'));
  // Replace only native pipe creation in this private module copy.
  module.WindowsPtyAgent = function () {
    return Object.assign(Object.create(WindowsPtyAgent.prototype), {
      _useConpty: true, _outSocket: new EventEmitter(), _flushDataAndCleanUp() {},
    });
  };
  for (const code of [0, 17]) {
    const terminal = new WindowsTerminal();
    const socket = terminal._agent.outSocket;
    const exits = [];
    terminal.onExit(event => exits.push(event.exitCode));
    socket.emit('ready_datapipe');
    const events = [() => socket.emit('close'), () => terminal._agent._$onProcessExit(code)];
    if (code) events.reverse();
    events[0]();
    assert.deepEqual(exits, []);
    events[1]();
    assert.deepEqual(exits, [code]);
  }
  for (const connected of [true, false]) {
    const terminal = new WindowsTerminal();
    const exits = [];
    terminal.onExit(event => exits.push(event.exitCode));
    const socket = terminal._agent.outSocket;
    terminal._agent.kill = () => {
      socket.emit('close');
      terminal._agent._$onProcessExit(1);
    };
    if (connected) socket.emit('ready_datapipe');
    terminal.kill();
    if (!connected) socket.emit('ready_datapipe');
    assert.deepEqual(exits, [1], 'a silent terminal can be stopped before its first write');
  }
  for (const alreadyExited of [true, false]) {
    const enumerated = Promise.withResolvers();
    const actions = [];
    const agent = Object.assign(new module.WindowsPtyAgent(), {
      _inSocket: {},
      _getConsoleProcessList() { actions.push('enumerate'); return enumerated.promise },
      _ptyNative: { kill() { actions.push('close') } },
      _conoutSocketWorker: { dispose() { actions.push('dispose') } },
    });
    agent.kill();
    agent.kill();
    assert.deepEqual(actions, ['enumerate']);
    if (alreadyExited) agent._$onProcessExit(0);
    enumerated.resolve([]);
    await enumerated.promise;
    assert.deepEqual(actions, alreadyExited ? ['enumerate'] : ['enumerate', 'close', 'dispose']);
  }
});

// Verify the full-width characters in the PTY itself, before measuring the
// desktop renderer. Keep the producer alive until the screen has consumed it.
test('native terminal preserves mixed Chinese and ASCII rows and their cell positions', async t => {
  const cwd = mkdtempSync(join(tmpdir(), 'mokrew-width-'));
  t.after(() => rmSync(cwd, { recursive: true, force: true, maxRetries: 5 }));
  const { file: fixture, rows, done } = terminalWidthFixture(cwd, 'A中文B', 'ABCDEF');
  const shells = [['Node', process.execPath, [fixture]]];
  if (process.platform === 'win32') {
    shells.push(['CMD', 'cmd.exe', ['/d', '/c', 'chcp 65001 >nul && node ' + fixture]]);
    shells.push(['PowerShell', 'powershell.exe', ['-NoProfile', '-Command',
      '[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false); node ' + fixture]]);
  }
  for (const [name, file, args] of shells) {
    await t.test(name, async () => {
      const pty = spawn(file, args, { cwd, cols: 32, rows: 12, name: 'xterm-256color' });
      const screen = tuiScreen(pty, 32, 12);
      let exited = false;
      const closed = new Promise(resolve => pty.onExit(result => { exited = true; resolve(result) }));
      let raw = '';
      pty.onData(data => { raw += data });
      try {
        await screen.wait(text => text.includes(rows[1]), 'Missing ASCII reference');
        const lines = screen.lines();
        for (const text of rows) {
          const row = lines.indexOf(text);
          assert.ok(row >= 0, JSON.stringify({ raw, lines }));
          assert.equal(screen.cell(6, row)?.getChars(), '|');
        }
        pty.write('\r');
        await screen.wait(text => text.includes(done), 'Terminal producer did not finish');
        const exit = await Promise.race([closed, delay(8000, null, { ref: false })]);
        assert.equal(exit?.exitCode, 0, 'The terminal producer must exit normally');
      } finally {
        screen.dispose();
        if (!exited) pty.kill();
      }
    });
  }
});
