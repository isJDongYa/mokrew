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
import test from 'node:test';
import { readFileSync } from 'node:fs';
import { isDecision, isPrompt, isRequest, readResult } from '../packages/growth.browser/dist/chrome-extension/protocol.js';
import { ExtensionBridge } from '../packages/growth.browser/dist/extension-bridge.js';

test('the loadable extension contains all four checked modules', () => {
  for (const file of ['background.js', 'native-host.js', 'protocol.js', 'share.js']) {
    const contents = dir => readFileSync(new URL('../packages/growth.browser/' + dir + '/chrome-extension/' + file, import.meta.url), 'utf8');
    assert.equal(contents('assets'), contents('dist'));
  }
});

test('Chrome extension rejects malformed commands before calling the browser', () => {
  const command = (method, params) => isRequest({ id: 'r1', method, params });
  assert.ok(command('group.create', { windowId: 1, tabIds: [0, 4], properties: { color: 'pink', collapsed: false } }));
  assert.ok(command('tab.move', { windowId: 0, tabId: 2, index: -1 }));
  assert.ok(!command('tab.move', { windowId: '0', tabId: 2, index: -1 }));
  assert.ok(!command('group.add', { groupId: 8, tabIds: [] }));
  assert.ok(!command('group.update', { groupId: 8, properties: { collapsed: 1 } }));
  assert.ok(!command('group.ungroup', { tabIds: [2, '3'] }));
  assert.ok(!command('share', { kind: 'profile', title: '' }));
  assert.ok(!command('other', {}));
  assert.ok(!isRequest(null));
});

test('sharing checks the prompt, decision and granted scope', () => {
  const prompt = { kind: 'window', title: 'test', options: [{ label: 'Window 1', id: 1 }] };
  assert.ok(isPrompt(prompt));
  assert.ok(!isPrompt({ ...prompt, options: [{ label: 'Window 1', id: '1' }] }));
  assert.ok(isDecision({ request: 't', action: 'allow', id: 1 }));
  assert.ok(!isDecision({ request: 't', action: 'allow' }));
  assert.ok(!isDecision({ request: 1, action: 'deny' }));
  const cmd = { method: 'share', params: { kind: 'tab', title: 'test' } };
  assert.deepEqual(readResult(cmd, { kind: 'tab', id: 1 }), { kind: 'tab', id: 1 });
  assert.throws(() => readResult(cmd, { kind: 'window', id: 1 }), /Chrome/);
});

test('native messaging checks nested replies and releases failed requests', async t => {
  const bridge = new ExtensionBridge(() => {});
  t.after(() => bridge.close());
  const peer = bridge.join();
  const { signal } = new AbortController();
  const send = async result => {
    const pending = bridge.call(peer, { method: 'inventory', params: {} }, signal);
    const { id } = await bridge.next(peer, signal);
    bridge.reply(peer, { id, result });
    return pending;
  };
  const valid = { windows: [{ id: 1, focused: true }], tabs: [], groups: [{ id: 1, windowId: 1, color: 'blue', collapsed: false }] };
  await assert.rejects(send({ ...valid, tabs: [{ id: 42 }] }), /Chrome/);
  await assert.rejects(send({ ...valid, groups: [null] }), /Chrome/);
  assert.deepEqual(await send(valid), valid);
  const pending = bridge.call(peer, { method: 'inventory', params: {} }, signal);
  bridge.leave(peer);
  await assert.rejects(pending, /断开/);
});
