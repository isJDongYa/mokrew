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
