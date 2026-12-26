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
import headless, { type Terminal } from '@xterm/headless';

// ConPTY emits screen updates. At the bottom margin it can scroll, move back
// one row, repaint the last cell and then wrap. A command's text resource must
// contain the resulting logical lines, while the live PTY keeps the original VT.
export class ConptyOutput {
  private readonly screen: Terminal;
  private ready: Promise<void>;
  private first = 0;
  private pending = '';

  constructor(display: Terminal, private readonly save: (text: string) => void) {
    // Keep the cursor coordinates but never copy a previous command's cells.
    this.screen = new headless.Terminal({ allowProposedApi: true, cols: display.cols, rows: display.rows, scrollback: 1 });
    this.ready = new Promise(resolve => display.write('', () => {
      this.first = display.buffer.active.cursorY;
      this.screen.write('\x1b[' + (this.first + 1) + ';1H');
      resolve();
    }));
    this.screen.onScroll(() => {
      const buffer = this.screen.buffer.active;
      if (buffer.type !== 'normal' || !buffer.baseY) return;
      if (this.first > 0 && !buffer.getLine(buffer.baseY - 1)?.translateToString(true)) { this.first--; return }
      this.first = 0;
      this.pending += this.line(buffer.baseY - 1);
      if (this.pending.length >= 8192) { this.save(this.pending); this.pending = '' }
    });
  }

  private line(index: number): string {
    const buffer = this.screen.buffer.active;
    const text = buffer.getLine(index)?.translateToString(true) ?? '';
    return buffer.getLine(index + 1)?.isWrapped ? text : text + '\n';
  }

  private viewport(): string {
    const buffer = this.screen.buffer.active;
    // A cursor movement can leave content both above the starting position
    // and below the final cursor (for example an in-place progress display).
    let start = buffer.baseY + this.first;
    let end = buffer.baseY + buffer.cursorY;
    for (let row = buffer.baseY; row < start; row++) {
      if (buffer.getLine(row)?.translateToString(true)) start = row;
    }
    for (let row = buffer.length - 1; row > end; row--) {
      if (buffer.getLine(row)?.translateToString(true)) end = row;
    }
    let text = '';
    for (let index = start; index < end; index++) text += this.line(index);
    return text + (buffer.getLine(end)?.translateToString(true) ?? '');
  }

  preview(): string { return this.pending + this.viewport() }
  write(text: string): void { void this.ready.then(() => this.screen.write(text)) }
  resize(cols: number, rows: number): void {
    // Reflow uncommitted text at the new width. Resizing a live xterm with
    // one scrollback row can discard part of the current logical line.
    this.ready = this.ready.then(() => new Promise<void>(resolve => this.screen.write('', () => {
      const visible = this.viewport();
      this.screen.reset();
      this.screen.resize(cols, rows);
      this.first = Math.min(rows - 1, this.first);
      this.screen.write('\x1b[' + (this.first + 1) + ';1H' + visible.replaceAll('\n', '\r\n'));
      resolve();
    })));
  }

  finish(done: () => void): void {
    void this.ready.then(() => this.screen.write('', () => {
      this.save(this.preview());
      this.screen.dispose();
      done();
    }));
  }
}
