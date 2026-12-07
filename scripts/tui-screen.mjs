import { EventEmitter } from 'node:events';
import xterm from '@xterm/xterm';

/** Reconstruct the live screen from both full frames and incremental ANSI writes. */
export function tuiScreen(pty, columns, rows) {
  const terminal = new xterm.Terminal({ cols: columns, rows, scrollback: 0, allowProposedApi: true });
  const events = new EventEmitter();
  let bytes = 0;
  let disposed = false;
  const subscription = pty.onData(data => {
    bytes += Buffer.byteLength(data);
    terminal.write(data, () => { if (!disposed) events.emit('screen') });
  });
  const lines = () => {
    const active = terminal.buffer.active;
    return Array.from({ length: terminal.rows }, (_, row) => active.getLine(row)?.translateToString(true, 0, terminal.cols) ?? '');
  };
  const text = () => lines().join('\n');
  return {
    lines, text,
    get bytes() { return bytes },
    resize(cols, height) { terminal.resize(cols, height); pty.resize(cols, height) },
    wait(test, label, timeout = 8000) {
      if (test(text())) return Promise.resolve();
      return new Promise((resolve, reject) => {
        const finish = error => {
          clearTimeout(timer);
          events.off('screen', check);
          if (error) reject(error);
          else resolve();
        };
        const check = () => { if (test(text())) finish() };
        const timer = setTimeout(() => finish(new Error(label + '\n' + text())), timeout);
        events.on('screen', check);
      });
    },
    dispose() {
      disposed = true;
      subscription.dispose();
      terminal.dispose();
    },
  };
}
