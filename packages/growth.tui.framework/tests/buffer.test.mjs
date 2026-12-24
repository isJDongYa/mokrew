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
  diffBuffers,
  measureTextWidth,
  style,
} from '../dist/index.js';

test('measures ASCII, CJK, combining marks, and emoji terminal widths', () => {
  assert.equal(measureTextWidth('abc'), 3);
  assert.equal(measureTextWidth('你好'), 4);
  assert.equal(measureTextWidth('a你'), 3);
  assert.equal(measureTextWidth('e\u0301'), 1);
  assert.equal(measureTextWidth('🙂'), 2);
  assert.equal(measureTextWidth('❤️'), 2);
});

test('writes wide graphemes into cells and marks continuation cells', () => {
  const buffer = Buffer.empty(6, 2);

  buffer.writeText(0, 0, 'A你B', style({ fg: 'red', bold: true }));

  assert.equal(buffer.cellAt(0, 0).symbol, 'A');
  assert.equal(buffer.cellAt(1, 0).symbol, '你');
  assert.equal(buffer.cellAt(1, 0).width, 2);
  assert.equal(buffer.cellAt(2, 0).continuation, true);
  assert.equal(buffer.cellAt(3, 0).symbol, 'B');
  assert.deepEqual(buffer.toPlainTextLines(), ['A你B  ', '      ']);
});

test('overwriting a wide grapheme clears stale continuation cells', () => {
  const buffer = Buffer.empty(4, 1);

  buffer.writeText(0, 0, '你');
  buffer.writeText(0, 0, 'A');

  assert.equal(buffer.cellAt(0, 0).symbol, 'A');
  assert.equal(buffer.cellAt(1, 0).symbol, ' ');
  assert.equal(buffer.cellAt(1, 0).continuation, false);
});

test('diffs changed cells with coordinates and style changes', () => {
  const previous = Buffer.empty(4, 1);
  const next = previous.clone();

  next.writeText(1, 0, 'Hi', style({ fg: 'green' }));

  assert.deepEqual(diffBuffers(previous, next).map((patch) => ({
    x: patch.x,
    y: patch.y,
    symbol: patch.cell.symbol,
    fg: patch.cell.style.fg,
  })), [
    { x: 1, y: 0, symbol: 'H', fg: 'green' },
    { x: 2, y: 0, symbol: 'i', fg: 'green' },
  ]);
});
