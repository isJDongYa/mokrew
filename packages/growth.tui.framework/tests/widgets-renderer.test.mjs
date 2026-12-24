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
  Box,
  Buffer,
  List,
  Text,
  diffBuffers,
  rect,
  renderAnsi,
  style,
} from '../dist/index.js';

test('renders text, boxes, and lists into a cell buffer', () => {
  const buffer = Buffer.empty(20, 6);

  new Box({
    border: true,
    title: 'Files',
    child: new List({
      items: ['src', 'tests'],
      selectedIndex: 1,
      selectedStyle: style({ inverse: true }),
    }),
  }).render(buffer, rect(0, 0, 12, 5));

  new Text('OK', style({ fg: 'green' })).render(buffer, rect(14, 1, 4, 1));

  assert.deepEqual(buffer.toPlainTextLines().slice(0, 5), [
    '+ Files ---+        ',
    '|src       |  OK    ',
    '|tests     |        ',
    '|          |        ',
    '+----------+        ',
  ]);
  assert.equal(buffer.cellAt(1, 2).style.inverse, true);
  assert.equal(buffer.cellAt(14, 1).style.fg, 'green');
});

test('renders ANSI from full buffers and diff buffers', () => {
  const previous = Buffer.empty(4, 1);
  const next = previous.clone();
  next.writeText(1, 0, 'A', style({ fg: 'red' }));

  const full = renderAnsi(next);
  const diff = renderAnsi(next, diffBuffers(previous, next));

  assert.match(full, /\x1b\[1;1H/);
  assert.match(full, /A/);
  assert.equal(diff, '\x1b[1;2H\x1b[31mA\x1b[0m');
});

test('renders ANSI with a base style instead of resetting after every cell', () => {
  const buffer = Buffer.empty(2, 1, style({ bg: '#2f2f2f' }));
  buffer.writeText(0, 0, 'A', style({ fg: '#d7dadf', bg: '#2f2f2f' }));
  buffer.writeText(1, 0, 'B', style({ fg: '#d7dadf', bg: '#2f2f2f' }));

  const output = renderAnsi(buffer, undefined, {
    baseStyle: style({ fg: '#d7dadf', bg: '#2f2f2f' }),
    colorDepth: 24,
  });

  assert.match(output, /^\x1b\[38;2;215;218;223;48;2;47;47;47m/);
  assert.equal((output.match(/\x1b\[0m/g) || []).length, 1);
  assert.equal((output.match(/\x1b\[38;2/g) || []).length, 1);
  assert.match(output, /A/);
  assert.match(output, /B/);
});
