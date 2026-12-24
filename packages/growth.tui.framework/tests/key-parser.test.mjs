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
import { KeyParser } from '../dist/index.js';

test('key parser preserves terminal-emitted modifier combinations', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x00').events[0], {
    kind: 'key',
    name: '2',
    text: '2',
    ctrl: true,
  });
  assert.deepEqual(parser.feed('\x03').events[0], {
    kind: 'key',
    name: 'c',
    ctrl: true,
  });
  assert.deepEqual(parser.feed('\x1bb').events[0], {
    kind: 'key',
    name: 'b',
    text: 'b',
    alt: true,
  });
  assert.deepEqual(parser.feed('\x1b[107;16u').events[0], {
    kind: 'key',
    name: 'k',
    text: 'k',
    ctrl: true,
    alt: true,
    meta: true,
    shift: true,
  });
  assert.deepEqual(parser.feed('\x1b[50;5u').events[0], {
    kind: 'key',
    name: '2',
    text: '2',
    ctrl: true,
  });
  assert.deepEqual(parser.feed('\x1b[27;5;50~').events[0], {
    kind: 'key',
    name: '2',
    text: '2',
    ctrl: true,
  });
  assert.deepEqual(parser.feed('\x1b[27;5;50u').events[0], {
    kind: 'key',
    name: '2',
    text: '2',
    ctrl: true,
  });
  assert.deepEqual(parser.feed('\x1b[6;2~\x1b[5;2~').events, [
    { kind: 'key', name: 'pagedown', shift: true },
    { kind: 'key', name: 'pageup', shift: true },
  ]);
});

test('key parser preserves terminal-emitted function keys', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x1bOP').events[0], {
    kind: 'key',
    name: 'f1',
  });
  assert.deepEqual(parser.feed('\x1bOQ').events[0], {
    kind: 'key',
    name: 'f2',
  });
  assert.deepEqual(parser.feed('\x1b[11~').events[0], {
    kind: 'key',
    name: 'f1',
  });
  assert.deepEqual(parser.feed('\x1b[12~').events[0], {
    kind: 'key',
    name: 'f2',
  });
  assert.deepEqual(parser.feed('\x1b[1;5P').events[0], {
    kind: 'key',
    name: 'f1',
    ctrl: true,
  });
});

test('key parser treats legacy and enhanced keypad paging keys alike', () => {
  const parser = new KeyParser();
  const legacy = parser.feed('\x1bOm\x1bOk\x1b[5~\x1b[6~').events;
  assert.deepEqual(parser.feed('\x1b[57412u\x1b[57413u\x1b[57421u\x1b[57422u').events, legacy);
  assert.deepEqual(parser.feed('\x1b[57413;1:2u').events[0], { kind: 'key', name: '+', text: '+', phase: 'repeat' });
});

test('key parser preserves terminal-emitted modifier-only keys', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x1b[57441u').events[0], {
    kind: 'key',
    name: 'shift',
    shift: true,
    modifier: 'shift',
  });
  assert.deepEqual(parser.feed('\x1b[57442u').events[0], {
    kind: 'key',
    name: 'ctrl',
    ctrl: true,
    modifier: 'ctrl',
  });
  assert.deepEqual(parser.feed('\x1b[57443u').events[0], {
    kind: 'key',
    name: 'alt',
    alt: true,
    modifier: 'alt',
  });
  assert.deepEqual(parser.feed('\x1b[57444u').events[0], {
    kind: 'key',
    name: 'meta',
    meta: true,
    modifier: 'meta',
  });
});

test('key parser preserves enhanced keyboard key phases', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x1b[57442;5:1u').events[0], {
    kind: 'key',
    name: 'ctrl',
    ctrl: true,
    modifier: 'ctrl',
    phase: 'press',
  });
  assert.deepEqual(parser.feed('\x1b[57442;1:3u').events[0], {
    kind: 'key',
    name: 'ctrl',
    modifier: 'ctrl',
    phase: 'release',
  });
  assert.deepEqual(parser.feed('\x1b[107;5:2u').events[0], {
    kind: 'key',
    name: 'k',
    text: 'k',
    ctrl: true,
    phase: 'repeat',
  });
});
