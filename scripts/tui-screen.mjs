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
import { EventEmitter } from 'node:events';
import xterm from '@xterm/xterm';

// A fresh CLI process loads the tree and connects to the runtime before
// writing the first frame. Subsequent redraws should still be prompt.
export const terminalStartupTimeout = 30_000;

/** Reconstruct the live screen from both full frames and incremental ANSI writes. */
export function tuiScreen(pty, columns, rows, { platform = process.platform } = {}) {
  const terminal = new xterm.Terminal({ cols: columns, rows, scrollback: 0, allowProposedApi: true });
  const events = new EventEmitter();
  let bytes = 0;
  let disposed = false;
  let complete = true;
  let tail = '';
  let pending = 0;
  let redraw;
  let exit;
  const publish = () => {
    complete = true;
    events.emit('screen');
    if (exit) events.emit('stopped');
  };
  const lifecycle = pty.onExit(result => {
    exit = result;
    clearTimeout(redraw);
    // A process can exit while xterm is still parsing the last write.
    if (!bytes) events.emit('stopped');
    else if (!pending) publish();
  });
  const subscription = pty.onData(data => {
    bytes += Buffer.byteLength(data);
    clearTimeout(redraw);
    pending++;
    complete = false;
    terminal.write(data, () => {
      if (disposed) return;
      // A PTY can split the new page number from the rest of the redraw. TerminalRuntime.draw
      // ends each TUI frame with cursor visibility, which can itself span two chunks.
      tail = (tail + data).slice(-6);
      if (--pending) return;
      if (exit || terminal.buffer.active.type !== 'alternate' || /\x1b\[\?25[hl]$/u.test(tail)) publish();
      // ConPTY repaints the console instead of forwarding our escape sequences.
      // An unchanged cursor mode may disappear entirely. Coalesce that repaint
      // until the parser and the input pipe have both been quiet for a frame.
      else if (platform === 'win32') redraw = setTimeout(publish, 32);
    });
  });
  const lines = () => {
    const active = terminal.buffer.active;
    return Array.from({ length: terminal.rows }, (_, row) => active.getLine(row)?.translateToString(true, 0, terminal.cols) ?? '');
  };
  const text = () => lines().join('\n');
  const failure = label => new Error(label + ' (' + bytes + ' bytes, '
    + (exit ? 'exit ' + exit.exitCode + ', signal ' + (exit.signal ?? 'none') : 'process active') + ')'
    + (bytes ? '\n' + text() : ''));
  return {
    lines, text,
    cell: (x, y) => terminal.buffer.active.getLine(y)?.getCell(x),
    get bytes() { return bytes },
    get exited() { return Boolean(exit) },
    resize(cols, height) { terminal.resize(cols, height); pty.resize(cols, height) },
    wait(test, label, timeout = bytes ? 8000 : terminalStartupTimeout) {
      if (exit && !bytes) return Promise.reject(failure(label));
      if (complete && test(text())) return Promise.resolve();
      if (exit && !pending) return Promise.reject(failure(label));
      return new Promise((resolve, reject) => {
        const finish = error => {
          clearTimeout(timer);
          events.off('screen', check);
          events.off('stopped', fail);
          if (error) reject(error);
          else resolve();
        };
        const check = () => { if (test(text())) finish() };
        const fail = () => finish(failure(label));
        const timer = setTimeout(fail, timeout);
        events.on('stopped', fail);
        events.on('screen', check);
      });
    },
    dispose() {
      disposed = true;
      clearTimeout(redraw);
      lifecycle.dispose();
      subscription.dispose();
      terminal.dispose();
    },
  };
}
