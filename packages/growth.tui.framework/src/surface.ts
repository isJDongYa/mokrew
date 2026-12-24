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
import { Buffer as Bytes } from 'node:buffer';
import { StringDecoder } from 'node:string_decoder';
import type { Tty, TuiFrame, TuiInput, TuiMarkdownRow, TuiSurface } from '@mokrew/contracts/tui';
import { Buffer } from './buffer.js';
import { FocusManager } from './focus.js';
import { resolveAnchoredOverlayRect } from './components.js';
import { renderMarkdown } from './markdown.js';
import { TextareaModel } from './textarea.js';
import { FrameScheduler } from './event-loop.js';
import { KeyParser } from './key.js';
import { TerminalRuntime } from './terminal.js';
import { StreamingText } from './streaming-text.js';
import { LineViewport, pageWindow } from './virtual-list.js';
import { measureTextWidth, segmentGraphemes, textColumnWindow, wrapText } from './width.js';

export class Surface implements TuiSurface {
  private scheduler?: FrameScheduler;
  private stop?: () => void;
  private closed = false;

  constructor(private readonly tty: Tty, private readonly released: () => void = () => {}) {}

  graphemes = segmentGraphemes;
  wrap = wrapText;
  textWidth = measureTextWidth;
  columns = textColumnWindow;
  page = pageWindow;
  navigation() { return new FocusManager() }
  editor(value: string, cursor?: number) { return new TextareaModel({ value, ...(cursor !== undefined && { cursor }) }) }
  overlay(...[viewport, anchor, width, preferredHeight, minHeight]: Parameters<TuiSurface['overlay']>) {
    return resolveAnchoredOverlayRect(viewport, anchor, { width, preferredHeight, minHeight, placement: 'auto' }).rect;
  }
  markdown(value: string, width: number): TuiMarkdownRow[] {
    return renderMarkdown(value, { width, keepWide: true, blockLabel: language => language }).lines
      .map(({ plainText, spans, wide }) => ({ text: plainText, ...(wide !== undefined && { wide }), spans: spans.map(({ text, style }) => ({
        text, style: { ...(style.bold !== undefined && {bold: style.bold}), ...(style.italic !== undefined && {italic: style.italic}),
          ...(style.dim !== undefined && {dim: style.dim}), ...(style.underline !== undefined && {underline: style.underline}) }, code: style.fg === 'cyan',
      })) }));
  }
  lineViewport<T>() { return new LineViewport<T>() }
  streamingText(width: number) { return new StreamingText(width) }

  size() { return this.tty.size() }

  copy(text: string): boolean {
    // OSC 52 requests the clipboard of the terminal the user is looking at (also over SSH).
    // A terminal can decline it without acknowledging, so callers should not claim success.
    if (!text || this.closed || Bytes.byteLength(text) > 70_000) return false;
    this.tty.write('\x1b]52;c;' + Bytes.from(text).toString('base64') + '\x07');
    return true;
  }

  repaint(priority: 'input' | 'normal' = 'normal'): void {
    this.scheduler?.requestFrame({ priority });
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    if (this.stop) this.stop();
    else {
      try { this.tty.close() }
      finally { this.released() }
    }
  }

  async run(handlers: Parameters<TuiSurface['run']>[0], signal: AbortSignal): Promise<void> {
    if (this.closed || this.stop) throw new Error('TUI 界面已关闭或正在运行');
    const tty = this.tty;
    const done = Promise.withResolvers<void>();
    const finish = () => done.resolve();
    this.stop = finish;
    const terminal = new TerminalRuntime({
      stdout: { write: text => tty.write(text), getColorDepth: () => tty.colorDepth() },
      stdin: { setRawMode: enabled => tty.raw(enabled) },
      screenMode: 'alternate', captureMouse: 'drag', enhancedKeyboard: tty.enhancedKeyboard?.() ?? false, bracketedPaste: true,
    });
    let previousSize = this.size();
    let blocked = false;
    this.scheduler = new FrameScheduler({
      maxFps: 30,
      onError: done.reject,
      render: () => {
        if (blocked) return;
        const { columns, rows } = this.size();
        if (columns !== previousSize.columns || rows !== previousSize.rows) {
          terminal.invalidate();
          previousSize = { columns, rows };
        }
        let buffer: Buffer | undefined;
        let cursor = { x: 0, y: 0, visible: false };
        const frame: TuiFrame = {
          columns, rows,
          fill: style => { buffer = Buffer.empty(columns, rows, style) },
          put(x, y, text, width, style) {
            (buffer ??= Buffer.empty(columns, rows)).writeText(x, y, text, style, width);
          },
          cursor: (x, y) => { cursor = { x, y, visible: true } },
          hideCursor: () => { cursor = { x: 0, y: 0, visible: false } },
        };
        handlers.render(frame);
        blocked = !terminal.draw(buffer ?? Buffer.empty(columns, rows), { takeBuffer: true, cursor });
      },
    });
    const decoder = new StringDecoder();
    const parser = new KeyParser();
    let escape: ReturnType<typeof setTimeout> | undefined;
    const bytes = (chunk: Uint8Array) => {
      clearTimeout(escape);
      for (const { event, raw } of parser.feedInspected(decoder.write(chunk)).inspections) {
        const mouse = /^\x1b\[<(\d+);(\d+);(\d+)([mM])$/u.exec(raw);
        if (mouse && event.kind !== 'paste') {
          if (mouse[4] === 'M') handlers.input({
            kind: 'mouse', button: Number(mouse[1]), x: Number(mouse[2]) - 1, y: Number(mouse[3]) - 1,
          });
          continue;
        }
        if (event.kind === 'key' && event.phase === 'release') continue;
        const input: TuiInput = { ...event, sequence: event.kind === 'paste' ? event.text : raw };
        handlers.input(input);
      }
      if (parser.hasPendingEscape()) {
        escape = setTimeout(() => {
          for (const event of parser.flushPending().events) handlers.input({ ...event, sequence: '\x1b' });
        }, 25);
      }
    };
    let unlisten: (() => void) | undefined;
    try {
      if (signal.aborted) return;
      signal.addEventListener('abort', finish, { once: true });
      unlisten = tty.listen({
        data: bytes,
        resize: () => this.repaint('input'),
        drain: () => { blocked = false; this.repaint('input') },
        close: finish,
        error: done.reject,
      });
      terminal.start();
      this.repaint('input');
      await done.promise;
    } finally {
      this.closed = true;
      signal.removeEventListener('abort', finish);
      clearTimeout(escape);
      this.scheduler.dispose();
      try { terminal.destroy() }
      finally {
        unlisten?.();
        try { tty.close() }
        finally { this.released() }
      }
    }
  }
}
