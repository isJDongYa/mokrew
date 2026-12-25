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
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { spawn } from 'node-pty';
import { terminalWidthFixture } from '../scripts/terminal-width-fixture.mjs';
import { tuiScreen } from '../scripts/tui-screen.mjs';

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
