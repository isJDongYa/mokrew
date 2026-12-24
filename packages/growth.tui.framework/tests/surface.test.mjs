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
import { test } from 'node:test';
import { Buffer, LineViewport, measureTextWidth, StreamingText, Surface, TerminalRuntime, wrapText } from '../dist/index.js';

test('indexed view slices across blocks and skips empty blocks', () => {
  const view = new LineViewport();
  for (let index = 0; index < 10000; index++) {
    view.append([]);
    view.append([String(index), 'next']);
  }
  assert.deepEqual(view.slice(19995, 19999), ['next', '9998', 'next', '9999']);
  assert.deepEqual(view.slice(20000, 20002), []);
});

test('joined emoji use the same columns for measuring and drawing', () => {
  assert.equal(measureTextWidth('a👨‍👩‍👧‍👦🇨🇳e\u0301'), 6);
});

test('append-only streaming agrees with wrapping after split emoji and replacement', () => {
  const view = new StreamingText(8);
  let text = '';
  for (const chunk of ['0123456789'.repeat(21), '汉', '👨', '\u200d', '👩', '\n\n', 'e', '\u0301', '\n']) {
    text += chunk;
    view.update(text);
    assert.deepEqual(view.slice(0, view.length), wrapText(text, 8));
  }
  view.update('replace');
  assert.deepEqual(view.slice(0, 1), ['replace']);
  view.update('');
  assert.equal(view.length, 0);
});

test('contiguous patches send a single cursor move and unchanged frames stay silent', () => {
  const writes = [];
  const terminal = new TerminalRuntime({ stdout: { write: value => { writes.push(value); return true } } });
  const frame = Buffer.empty(5, 1);
  frame.writeText(0, 0, 'abc');
  terminal.draw(frame);
  assert.equal(writes[0], '\x1b[1;1Habc  ');
  terminal.draw(frame);
  assert.equal(writes.length, 1);
  frame.writeText(1, 0, '岚');
  terminal.draw(frame);
  assert.equal(writes[1], '\x1b[1;2H岚');
});

test('an independent surface app reads and renders input after backpressure', async () => {
  const writes = [];
  const events = [];
  let modes;
  let busy = false;
  let closed = false;
  let released = false;
  const tty = {
    size: () => ({ columns: 16, rows: 3 }), colorDepth: () => 24,
    write(value) { writes.push(value); return !busy },
    raw(value) { modes = value },
    listen(value) { this.events = value; return () => { this.events = undefined } },
    close() { closed = true },
  };
  const app = new Surface(tty, () => { released = true });
  const controller = new AbortController();
  const running = app.run({
    render: frame => frame.put(0, 0, events.at(-1)?.text ?? 'Ready', 16),
    input(event) { events.push(event); app.repaint('input') },
  }, controller.signal);
  assert.equal(modes, true);
  assert.match(writes.join(''), /Ready/u);
  busy = true;
  tty.events.data(globalThis.Buffer.from('x'));
  const blocked = writes.length;
  tty.events.data(globalThis.Buffer.from('\x1b[200~你好\n'));
  tty.events.data(globalThis.Buffer.from('世界\x1b[201~'));
  assert.equal(writes.length, blocked);
  assert.deepEqual(events.at(-1), { kind: 'paste', text: '你好\n世界', sequence: '你好\n世界' });
  busy = false;
  tty.events.drain();
  assert.match(writes.at(-1), /你好/u);
  tty.events.data(globalThis.Buffer.from('\x1b'));
  tty.events.data(globalThis.Buffer.from('\r'));
  assert.deepEqual(events.at(-1), { kind: 'key', name: 'enter', alt: true, sequence: '\x1b\r' });
  controller.abort();
  await running;
  assert.equal(modes, false);
  assert.equal(closed, true);
  assert.equal(released, true);
});
