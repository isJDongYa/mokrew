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
  OverlayStack,
  PickerState,
  rect,
} from '../dist/index.js';

test('overlay stack closes notices before modal overlays and preserves return focus', () => {
  const stack = new OverlayStack();
  stack.push({ id: 'command', kind: 'command', rect: rect(10, 2, 20, 6), input: 'modal', closable: true, returnFocusId: 'files:list' });
  stack.push({ id: 'notice', kind: 'notice', rect: rect(50, 1, 20, 3), input: 'escape-only', closable: true, escapePriority: 100 });

  assert.equal(stack.topInteractive()?.id, 'command');
  assert.equal(stack.escapeTarget()?.id, 'notice');
  assert.equal(stack.dismissEscape()?.id, 'notice');
  assert.equal(stack.topInteractive()?.id, 'command');

  const command = stack.dismissEscape();
  assert.equal(command?.id, 'command');
  assert.equal(command?.returnFocusId, 'files:list');
  assert.equal(stack.top(), null);
});

test('picker state skips disabled entries and confirms selected value', () => {
  const picker = new PickerState([
    { id: 'home', label: 'Home', value: '/home' },
    { id: 'root', label: 'Root', value: '/', disabled: true },
    { id: 'workspace', label: 'Workspace', value: '/repo' },
  ]);

  assert.equal(picker.selected()?.id, 'home');
  picker.move(1);
  assert.equal(picker.selected()?.id, 'workspace');
  picker.move(1);
  assert.equal(picker.selected()?.id, 'home');
  assert.equal(picker.confirm(), '/home');
});
