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
import test from 'node:test';
import assert from 'node:assert/strict';
import {
  Buffer,
  Textarea,
  TextareaModel,
  rect,
  style,
} from '../dist/index.js';

test('textarea model edits multiple lines and reports cursor position', () => {
  const model = new TextareaModel({ value: 'Hello\nWorld' });

  model.moveToStart();
  model.insert('Say ');
  model.moveToEnd();
  model.newline();
  model.insert('!');

  assert.equal(model.value, 'Say Hello\nWorld\n!');
  assert.deepEqual(model.cursorPoint(), { row: 2, column: 1 });
});

test('textarea handles key events for text editing and submit', () => {
  const model = new TextareaModel({ value: 'a' });

  assert.equal(model.handleKey({ kind: 'key', name: 'b', text: 'b' }), 'handled');
  assert.equal(model.handleKey({ kind: 'key', name: 'enter' }), 'newline');
  assert.equal(model.handleKey({ kind: 'key', name: 'enter', alt: true }), 'submit');
  assert.equal(model.value, 'ab\n');
});

test('textarea widget renders placeholder, value, and cursor style', () => {
  const emptyBuffer = Buffer.empty(10, 2);
  new Textarea(new TextareaModel({ placeholder: 'Type...' }), {
    placeholderStyle: style({ dim: true }),
  }).render(emptyBuffer, rect(0, 0, 10, 2));

  assert.equal(emptyBuffer.toPlainTextLines()[0], 'Type...   ');
  assert.equal(emptyBuffer.cellAt(0, 0).style.dim, true);

  const valueBuffer = Buffer.empty(10, 2);
  new Textarea(new TextareaModel({ value: 'Hi', cursor: 1 }), {
    cursorStyle: style({ inverse: true }),
  }).render(valueBuffer, rect(0, 0, 10, 2));

  assert.equal(valueBuffer.toPlainTextLines()[0], 'Hi        ');
  assert.equal(valueBuffer.cellAt(1, 0).style.inverse, true);
});

test('wrapped editor maps pointer columns to graphemes and replaces a selection', () => {
  const model = new TextareaModel({ value: '甲🙂乙\nnext' });
  const rows = model.rows(4);
  assert.deepEqual(rows, [{ text: '甲🙂', start: 0 }, { text: '乙', start: 3 }, { text: 'next', start: 5 }]);
  model.setCursor(model.offsetAt(rows[0], 1));
  model.edit({ kind: 'key', name: 'right', shift: true, sequence: '' }, true, 4);
  assert.equal(model.value.slice(model.selection.start, model.selection.end), '🙂');
  model.edit({ kind: 'paste', text: '中', sequence: '' }, true, 4);
  assert.equal(model.value, '甲中乙\nnext');
  model.edit({ kind: 'key', name: 'j', ctrl: true, sequence: '' }, true, 4);
  assert.equal(model.value, '甲中\n乙\nnext');
});
