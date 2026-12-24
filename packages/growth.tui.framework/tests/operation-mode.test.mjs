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
  createOperationInputState,
  flushOperationInput,
  routeOperationInput,
} from '../dist/index.js';

test('z c x v select persistent native operation modes outside text input', () => {
  let state = createOperationInputState();
  for (const mode of ['c', 'x', 'v', 'z']) {
    const result = routeOperationInput(state, { kind: 'key', name: mode, text: mode });
    state = result.state;
    assert.deepEqual(result.actions, [{ kind: 'mode', mode }]);
    assert.equal(state.mode, mode);
  }

  const regular = routeOperationInput(state, { kind: 'key', name: '+', text: '+' });
  assert.deepEqual(regular.actions, [{ kind: 'key', event: { kind: 'key', name: '+', text: '+' } }]);
  assert.equal(regular.state.mode, 'z');
});

test('text input receives z c x v literally without changing the operation mode', () => {
  const initial = { ...createOperationInputState(), mode: 'c' };
  const result = routeOperationInput(initial, { kind: 'key', name: 'z', text: 'z' }, { textInput: true });
  assert.equal(result.state.mode, 'c');
  assert.deepEqual(result.actions, [{ kind: 'key', event: { kind: 'key', name: 'z', text: 'z' } }]);
});

test('hh opens contextual help while a single h remains a deferred navigation key', () => {
  const initial = createOperationInputState();
  const first = routeOperationInput(initial, { kind: 'key', name: 'h', text: 'h' }, { timestamp: 10 });
  assert.deepEqual(first.actions, []);
  assert.equal(first.state.pendingHelpAt, 10);

  const second = routeOperationInput(first.state, { kind: 'key', name: 'h', text: 'h' }, { timestamp: 30 });
  assert.deepEqual(second.actions, [{ kind: 'help' }]);
  assert.equal(second.state.pendingHelpAt, null);

  const pending = routeOperationInput(initial, { kind: 'key', name: 'h', text: 'h' }, { timestamp: 100 });
  const flushed = flushOperationInput(pending.state);
  assert.deepEqual(flushed.actions, [{ kind: 'key', event: { kind: 'key', name: 'h', text: 'h' } }]);
  assert.equal(flushed.state.pendingHelpAt, null);
});
