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
import { appendFileSync, cpSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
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

test('the shipped ConPTY agent releases both pipes and its worker after draining output', t => {
  const cwd = mkdtempSync(join(tmpdir(), 'mokrew-conpty-'));
  t.after(() => rmSync(cwd, { recursive: true, force: true, maxRetries: 5 }));
  const target = { platform: 'win32', arch: 'x64' };
  const file = join(cwd, 'lib/windowsPtyAgent.js');
  cpSync(new URL('../node_modules/node-pty/lib', import.meta.url), join(cwd, 'lib'), { recursive: true });
  prepareTerminalRuntime(cwd, target);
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
