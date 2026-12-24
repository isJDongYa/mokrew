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
  ActionRegistry,
  ModeActionMap,
} from '../dist/index.js';

test('action registry runs actions by id with context', async () => {
  const seen = [];
  const registry = new ActionRegistry();
  registry.register({
    id: 'session.send',
    title: 'Send message',
    run: (context) => {
      seen.push(context.text);
      return { type: 'sent', text: context.text };
    },
  });

  const result = await registry.run('session.send', { text: 'hello' });
  assert.deepEqual(seen, ['hello']);
  assert.deepEqual(result, { type: 'sent', text: 'hello' });
});

test('mode action map matches plain keys by operation mode and focus layer', () => {
  const keymap = new ModeActionMap();
  keymap.push({
    id: 'panel',
    bindings: [
      { mode: 'z', key: '+', action: 'page.vertical.next' },
      { mode: 'c', key: '+', action: 'page.horizontal.next' },
      { mode: 'x', key: 'd', action: 'selection.delete' },
      { mode: 'v', key: 's', action: 'app.status' },
    ],
  });
  keymap.push({
    id: 'input',
    enabled: (context) => context.focus === 'input',
    bindings: [{ mode: 'z', key: 'enter', action: 'input.confirm' }],
  });

  assert.equal(keymap.match('z', { kind: 'key', name: '+', text: '+' })?.action, 'page.vertical.next');
  assert.equal(keymap.match('c', { kind: 'key', name: '+', text: '+' })?.action, 'page.horizontal.next');
  assert.equal(keymap.match('x', { kind: 'key', name: 'd', text: 'd' })?.action, 'selection.delete');
  assert.equal(keymap.match('v', { kind: 'key', name: 's', text: 's' })?.action, 'app.status');
  assert.equal(keymap.match('z', { kind: 'key', name: 'enter' }, { focus: 'input' })?.action, 'input.confirm');
  assert.equal(keymap.match('z', { kind: 'key', name: 'enter' }, { focus: 'panel' }), null);
});
