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
import { EventEmitter } from 'node:events';
import { test } from 'node:test';
import { installGrowthWindows } from '../packages/growth.desktop/dist/growth-windows.js';

function window() {
  const win = new EventEmitter();
  win.webContents = new EventEmitter();
  win.webContents.setWindowOpenHandler = handler => { win.open = handler };
  win.isDestroyed = () => !!win.destroyed;
  win.destroy = () => {
    assert.equal(win.isDestroyed(), false);
    win.destroyed = true;
    win.emit('closed');
  };
  return win;
}

function workbench() {
  const owner = window();
  const sender = owner.webContents;
  let reserve;
  sender.ipc = { handle(name, fn) {
    assert.equal(name, 'mokrew/growth-window');
    reserve = fn;
  } };
  const policy = installGrowthWindows(owner, event => event.sender === sender && event.main, true);
  return { owner, sender, ...policy, reserve: (event = { sender, main: true }) =>
    ({ frameName: reserve(event), url: 'about:blank', features: '' }) };
}

test('Growth window reservations are scoped to one workbench and one empty window', t => {
  t.mock.timers.enable({ apis: ['Date'], now: 1000 });
  const a = workbench();
  const b = workbench();
  assert.throws(() => a.reserve({ sender: a.sender, main: false }));
  assert.throws(() => a.reserve({ sender: b.sender, main: true }));
  const view = a.reserve();
  assert.equal(b.open(view).action, 'deny');
  assert.equal(a.open({ ...view, frameName: 'mokrew-word-any' }), undefined);
  assert.equal(a.open({ ...view, url: 'https://example.invalid/' }).action, 'deny');
  assert.equal(a.open({ ...view, postBody: {} }).action, 'deny');
  assert.equal(a.open({ ...view, features: 'width=300' }).action, 'deny');
  const result = a.open(view);
  assert.equal(result.action, 'allow');
  const { show, webPreferences } = result.overrideBrowserWindowOptions;
  assert.equal(show, false);
  assert.deepEqual(webPreferences, { nodeIntegration: false, contextIsolation: true, sandbox: true });
  assert.equal(a.open(view).action, 'deny');
  const expired = a.reserve();
  t.mock.timers.tick(5000);
  assert.equal(a.open(expired).action, 'deny');
});

test('Growth child windows cannot navigate, open nested windows or outlive the mounting document', () => {
  for (const reason of ['reload', 'renderer-exit', 'owner-close']) {
    const host = workbench();
    const view = host.reserve();
    const child = window();
    assert.equal(host.open(view).action, 'allow');
    assert.equal(host.attach(child, view), true);
    const duplicate = window();
    host.attach(duplicate, view);
    assert.equal(duplicate.isDestroyed(), true);
    assert.equal(child.open({ url: 'about:blank' }).action, 'deny');
    let blocked = false;
    child.webContents.emit('will-navigate', { preventDefault() { blocked = true } });
    assert.equal(blocked, true);
    host.sender.emit('did-start-navigation', { isMainFrame: true, isSameDocument: true });
    host.sender.emit('did-start-navigation', { isMainFrame: false, isSameDocument: false });
    assert.equal(child.isDestroyed(), false);
    const pending = host.reserve();
    if (reason === 'reload') host.sender.emit('did-start-navigation', { isMainFrame: true, isSameDocument: false });
    if (reason === 'renderer-exit') host.sender.emit('render-process-gone');
    if (reason === 'owner-close') host.owner.destroy();
    assert.equal(child.isDestroyed(), true);
    assert.equal(host.open(pending).action, 'deny');
  }
});
