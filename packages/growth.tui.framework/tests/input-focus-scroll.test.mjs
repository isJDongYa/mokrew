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
  FocusManager,
  KeyParser,
  ScrollState,
} from '../dist/index.js';

test('parses printable text, control keys, arrows, alt keys, and bracketed paste', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('a').events, [{ kind: 'key', name: 'a', text: 'a' }]);
  assert.deepEqual(parser.feed('+').events, [{ kind: 'key', name: '+', text: '+' }]);
  assert.deepEqual(parser.feed('-').events, [{ kind: 'key', name: '-', text: '-' }]);
  assert.deepEqual(parser.feed('\r').events, [{ kind: 'key', name: 'enter' }]);
  assert.deepEqual(parser.feed('\u0003').events, [{ kind: 'key', name: 'c', ctrl: true }]);
  assert.deepEqual(parser.feed('\x1b[A').events, [{ kind: 'key', name: 'up' }]);
  assert.deepEqual(parser.feed('\x1bb').events, [{ kind: 'key', name: 'b', alt: true, text: 'b' }]);
  assert.deepEqual(parser.feed('\x1b[200~hello\n\x1b[201~').events, [{
    kind: 'paste',
    text: 'hello\n',
  }]);
});

test('keeps incomplete escape sequences pending between chunks', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x1b['), { events: [], pending: '\x1b[' });
  assert.deepEqual(parser.feed('B'), { events: [{ kind: 'key', name: 'down' }], pending: '' });
});

test('flushes a standalone escape key while preserving split escape sequences', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x1b'), {
    events: [],
    pending: '\x1b',
  });
  assert.deepEqual(parser.feed('[A'), { events: [{ kind: 'key', name: 'up' }], pending: '' });

  const escapeParser = new KeyParser();
  assert.deepEqual(escapeParser.feed('\x1b'), { events: [], pending: '\x1b' });
  assert.deepEqual(escapeParser.flushPending(), { events: [{ kind: 'key', name: 'escape' }], pending: '' });

  const incompleteCsiParser = new KeyParser();
  assert.deepEqual(incompleteCsiParser.feed('\x1b['), { events: [], pending: '\x1b[' });
  assert.deepEqual(incompleteCsiParser.flushPending(), { events: [], pending: '' });
});

test('parses enhanced terminal ctrl-number key reports', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x1b[27u').events, [{ kind: 'key', name: 'escape' }]);
  assert.deepEqual(parser.feed('\x1b[49;5u').events, [{ kind: 'key', name: '1', text: '1', ctrl: true }]);
  assert.deepEqual(parser.feed('\x1b[50;6u').events, [{ kind: 'key', name: '2', text: '2', ctrl: true, shift: true }]);
  assert.deepEqual(parser.feed('\x1b[61;2u').events, [{ kind: 'key', name: '+', text: '+', shift: true }]);
  assert.deepEqual(parser.feed('\x1b[27;5;51~').events, [{ kind: 'key', name: '3', text: '3', ctrl: true }]);
  assert.deepEqual(parser.feed('\x1b[1;5A').events, [{ kind: 'key', name: 'up', ctrl: true }]);
  assert.deepEqual(parser.feed('\x1b[Z').events, [{ kind: 'key', name: 'tab', shift: true }]);
});

test('parses application keypad plus and minus as printable paging keys', () => {
  const parser = new KeyParser();

  assert.deepEqual(parser.feed('\x1bOk').events, [{ kind: 'key', name: '+', text: '+' }]);
  assert.deepEqual(parser.feed('\x1bOm').events, [{ kind: 'key', name: '-', text: '-' }]);
});

test('inspected key parsing preserves the raw terminal sequence for each normalized event', () => {
  const parser = new KeyParser();

  const result = parser.feedInspected('\x1b[97;1:2u');
  assert.deepEqual(result.events, [{ kind: 'key', name: 'a', text: 'a', phase: 'repeat' }]);
  assert.deepEqual(result.inspections, [{
    event: { kind: 'key', name: 'a', text: 'a', phase: 'repeat' },
    raw: '\x1b[97;1:2u',
  }]);
});

test('moves focus through enabled items and skips disabled entries', () => {
  const focus = new FocusManager();

  focus.register('left');
  focus.register('middle', { disabled: true });
  focus.register('right');

  assert.equal(focus.activeId, 'left');
  assert.equal(focus.focusNext(), 'right');
  assert.equal(focus.focusNext(), 'left');
  assert.equal(focus.focusPrevious(), 'right');
  assert.equal(focus.focus('middle'), false);
});

test('keeps sticky scroll at bottom until the user scrolls manually', () => {
  const scroll = new ScrollState({ viewportSize: 5, contentSize: 8, sticky: 'end' });

  assert.equal(scroll.offset, 3);

  scroll.updateContentSize(10);
  assert.equal(scroll.offset, 5);

  scroll.scrollBy(-2);
  assert.equal(scroll.offset, 3);

  scroll.updateContentSize(20);
  assert.equal(scroll.offset, 3);

  scroll.scrollToEnd();
  scroll.updateContentSize(22);
  assert.equal(scroll.offset, 17);
});
