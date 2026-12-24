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
import { readFileSync } from 'node:fs';
import { EventEmitter } from 'node:events';
import { runInNewContext } from 'node:vm';

function load({ entry = 'desktop', platform = 'darwin', globals = {}, replies = {} } = {}) {
  const file = new URL('../packages/growth.desktop/assets/' + entry + '-preload.cjs', import.meta.url);
  const ipc = new EventEmitter();
  const calls = [];
  ipc.invoke = async (name, ...args) => {
    calls.push([name, ...args]);
    return replies[name];
  };
  let bridge;
  const contextBridge = { exposeInMainWorld: (key, value) => {
    assert.equal(key, 'mokrew');
    bridge = value;
  } };
  runInNewContext(readFileSync(file, 'utf8'), {
    process: { platform }, setTimeout, clearTimeout, Uint8Array, ...globals,
    require(name) {
      assert.equal(name, 'electron');
      return { ipcRenderer: ipc, contextBridge };
    },
  });
  return { bridge, calls, ipc };
}

test('onboarding exposes just the connection and the two guide actions', async () => {
  const response = { token: 'abc', local: true };
  const { bridge, calls } = load({ entry: 'onboarding', replies: { 'mokrew/connection': response } });
  assert.deepEqual(Object.keys(bridge).sort(), ['connection', 'onboarding']);
  assert.deepEqual(await bridge.connection(), response);
  await bridge.onboarding.ready();
  await bridge.onboarding.complete();
  assert.deepEqual(calls.map(([channel]) => channel), ['mokrew/connection', 'mokrew/onboarding-ready', 'mokrew/onboarding-complete']);
});

test('office windows check nested native replies and preserve the tab and scroll position', async () => {
  const tab = { type: 'document', name: 'notes.docx', resource: 'doc' };
  const position = { id: 'a', revision: 1, mode: 'print', layout: 'page', top: 12, left: 0 };
  const response = { token: 'abc', local: true, officeWindow: { slot: 1, kind: 'word', tab, position } };
  const replies = { 'mokrew/connection': response, 'mokrew/word-workspace': true };
  const { bridge } = load({ replies });
  assert.deepEqual(await bridge.connection(), response);
  position.top = '12';
  await assert.rejects(bridge.connection(), /connection/);
  assert.equal(await bridge.wordWorkspace('locate', tab), true);
  await assert.rejects(bridge.wordWorkspace('bind', { tabs: [tab] }), /word-workspace/);
  replies['mokrew/word-workspace'] = [];
  assert.deepEqual(await bridge.wordWorkspace('bind', { tabs: [tab] }), []);
});

test('sheet listeners reject malformed scroll events and detach from both channels', () => {
  const { bridge, ipc } = load();
  const messages = [];
  const remove = bridge.onSheetScroll(position => messages.push(position), links => messages.push(links));
  ipc.emit('mokrew/sheet-scroll', {}, { x: 1, y: 0 });
  ipc.emit('mokrew/sheet-scroll', {}, { zoom: Infinity });
  ipc.emit('mokrew/sheet-links', {}, [{ id: 1 }]);
  ipc.emit('mokrew/sheet-links', {}, []);
  remove();
  ipc.emit('mokrew/sheet-scroll', {}, { revision: 1 });
  assert.deepEqual(messages, [{ x: 1, y: 0 }, []]);
  assert.equal(ipc.listenerCount('mokrew/sheet-links'), 0);
});

test('spelling, conversion and presentation menus respect platform capabilities', async () => {
  const { bridge } = load({ platform: 'linux' });
  assert.equal(bridge.convertChinese, undefined);
  assert.equal(bridge.setPresentationMenu, undefined);
  assert.equal(bridge.spellingLanguageOverride, false);
  const mac = load({ replies: { 'mokrew/word-spelling': [42] } });
  assert.equal(mac.bridge.spellingLanguageOverride, true);
  await assert.rejects(mac.bridge.wordSuggestions('page', 'en'), /word-spelling/);
  assert.equal((await mac.bridge.wordSuggestions('a/b', 'en')).length, 0);
  assert.equal(mac.calls.length, 1);
});

test('screen capture releases its frame, tracks and token on failure and cancellation', async () => {
  for (const cancelled of [false, true]) {
    const released = [];
    const track = { stop: () => released.push('track') };
    const stream = { getVideoTracks: () => [track], getTracks: () => [track] };
    const globals = {
      navigator: { mediaDevices: { getDisplayMedia: async () => stream } },
      ImageCapture: class { async grabFrame() { return { width: 4, height: 4, close: () => released.push('frame') }; } },
      OffscreenCanvas: class { getContext() { return null; } },
    };
    const { bridge, calls } = load({ globals, replies: {
      'mokrew/capture-screen': 'test-token', 'mokrew/capture-screen-end': cancelled ? 'cancelled' : 'closed',
    } });
    if (cancelled) assert.equal(await bridge.captureScreen(true), undefined);
    else await assert.rejects(bridge.captureScreen(true), /无法获取/);
    assert.deepEqual(released, ['frame', 'track']);
    assert.deepEqual(calls.at(-1), ['mokrew/capture-screen-end', 'test-token']);
  }
});
