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
import { FocusManager, TextareaModel, pageWindow, textColumnWindow } from '../dist/index.js';

const box = (id, x, y, disabled = false) => ({ id, x, y, width: 8, height: 1, disabled });

test('directional navigation favors the same lane and skips disabled targets', () => {
  const nav = new FocusManager();
  nav.layout([box('left', 0, 0), box('middle', 10, 0, true), box('right', 20, 0),
    box('below', 0, 4), box('diagonal', 9, 1)]);
  assert.equal(nav.direction('right'), 'right');
  assert.equal(nav.direction('left'), 'left');
  assert.equal(nav.direction('down'), 'below');
  assert.equal(nav.direction('down'), 'below');
  assert.equal(nav.hit(10, 0), undefined);
  nav.layout([box('new', 0, 4), box('other', 8, 4)], 'other');
  assert.equal(nav.activeId, 'other');
});

test('whole pages clamp at both ends and slice by terminal columns', () => {
  assert.deepEqual(pageWindow(38, 12, 26), { index: 3, count: 4, start: 36, end: 38 });
  assert.deepEqual(pageWindow(0, 0, -3), { index: 0, count: 1, start: 0, end: 0 });
  assert.equal(textColumnWindow('a中文b', 2, 4), ' 文b');
});

test('editing moves by grapheme boundaries and leaves plus and minus as text', () => {
  const editor = new TextareaModel({ value: '🙂你' });
  const key = (name, text) => ({ kind: 'key', name, text, sequence: text ?? '' });
  editor.edit(key('left'), true);
  editor.edit(key('backspace'), true);
  assert.equal(editor.value, '你');
  editor.edit(key('+', '+'), true);
  editor.edit(key('enter'), true);
  editor.edit(key('-', '-'), true);
  editor.edit(key('up'), true);
  assert.equal(editor.value, '+\n-你');
  assert.equal(editor.cursor, 1);
});

test('vertical editor movement follows wrapped screen rows and terminal columns', () => {
  const editor = new TextareaModel({ value: '甲乙丙丁ab', cursor: 3 });
  editor.edit({ kind: 'key', name: 'up', sequence: '' }, true, 4);
  assert.equal(editor.cursor, 1);
  editor.edit({ kind: 'key', name: 'down', sequence: '' }, true, 4);
  assert.equal(editor.cursor, 3);
});
