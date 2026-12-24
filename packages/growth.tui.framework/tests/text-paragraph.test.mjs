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
  Paragraph,
  line,
  rect,
  span,
  style,
  styledText,
  wrapLine,
} from '../dist/index.js';

test('wraps styled lines without losing span styles', () => {
  const wrapped = wrapLine(line([
    span('Hello ', style({ fg: 'green' })),
    span('世界', style({ bold: true })),
    span(' from Echo'),
  ]), 10);

  assert.deepEqual(wrapped.map((entry) => entry.plainText), [
    'Hello 世界',
    ' from Echo',
  ]);
  assert.equal(wrapped[0].spans[0].style.fg, 'green');
  assert.equal(wrapped[0].spans[1].style.bold, true);
});

test('closing punctuation wraps with the last styled character when both fit', () => {
  const text = line([span('已经完成', style({ bold: true })), span('。')]);
  const wrapped = wrapLine(text, 8);
  assert.deepEqual(wrapped.map(row => row.plainText), ['已经完', '成。']);
  assert.equal(wrapped[1].spans[0].style.bold, true);
  assert.equal(wrapped[1].spans.length, 2);
  assert.deepEqual(wrapLine(text, 2).map(row => row.plainText), ['已', '经', '完', '成', '。']);
});

test('paragraph renders wrapped and aligned text', () => {
  const buffer = Buffer.empty(12, 4);

  new Paragraph('Hello world from Echo', { wrap: true }).render(buffer, rect(0, 0, 12, 3));
  new Paragraph('OK', { align: 'center' }).render(buffer, rect(0, 3, 12, 1));

  assert.deepEqual(buffer.toPlainTextLines(), [
    'Hello world ',
    'from Echo   ',
    '            ',
    '     OK     ',
  ]);
});

test('paragraph renders styled spans into the buffer', () => {
  const buffer = Buffer.empty(8, 1);

  new Paragraph(styledText([
    line([
      span('Go', style({ fg: 'cyan' })),
      span('!', style({ bold: true })),
    ]),
  ])).render(buffer, rect(0, 0, 8, 1));

  assert.equal(buffer.toPlainTextLines()[0], 'Go!     ');
  assert.equal(buffer.cellAt(0, 0).style.fg, 'cyan');
  assert.equal(buffer.cellAt(2, 0).style.bold, true);
});
