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
// After npm run build, run node scripts/check-growth-views.mjs.
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import electron from 'electron';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';

function createProbe(path) {
  const base = { version: '1.0.0', needs: [], environment: [], dependencies: [], optionalDependencies: [] };
  const entry = './dist/index.js';
  const capability = { id: 'mokrew.web.module', version: 1, interaction: 'call', operations: ['script'], key: 'ui-probe' };
  const views = ['panel', 'editor', 'sidebar', 'bottom', 'floating', 'window', 'message'];
  const declaration = {
    ...base, id: 'probe', entry, isolation: 'local', activation: ['startup', 'dynamic'],
    provides: [{ id: 'probe.api', version: 1, interaction: 'call', operations: ['touch'] }], actions: ['touch'],
    tools: ['probe_touch'], toolDefinitions: [{ name: 'touch', description: 'Read view data', operation: 'touch', readOnly: true }],
    views, viewDefinitions: views.map(surface => ({
      id: surface, operation: 'touch', label: 'Probe-' + surface, module: capability.key, surface,
      ...(surface === 'message' ? {} : { placement: 'navigation' }),
      ...(surface === 'editor' ? { extensions: ['.probe'] } : {}),
    })),
    children: [{ name: 'ui', when: 'browser', expose: [capability], declaration: {
      ...base, id: 'probe.ui', entry: './dist/ui/index.js', provides: [capability],
      browser: { clientOnly: true, entries: ['dist/ui/index.js'], assets: [] },
    } }],
  };
  mkdirSync(join(path, 'dist/ui'), { recursive: true });
  writeFileSync(join(path, 'package.json'), JSON.stringify({ name: declaration.id, type: 'module', version: base.version, exports: entry }));
  writeFileSync(join(path, 'growth.json'), JSON.stringify(declaration));
  writeFileSync(join(path, entry), 'export function start(){ let n = 0; return { touch() { return { count: ++n } } } }');
  writeFileSync(join(path, 'dist/ui/index.js'), 'export ' + function mount(host, context) {
    const button = host.ownerDocument.createElement('button');
    button.dataset.probe = context.surface;
    button.textContent = context.surface;
    if (context.path) button.dataset.path = context.path;
    if (context.result) button.dataset.result = JSON.stringify(context.result);
    button.onclick = async () => { button.textContent = String((await context.invoke({})).count) };
    host.append(button);
    return () => {
      const disposed = globalThis.disposedViews ??= {};
      disposed[context.surface] = (disposed[context.surface] || 0) + 1;
      button.remove();
    };
  }.toString());
}

// A real tool call supplies the receipt for the message card. No provider or user account is required.
async function createConversation(runtime, url) {
  await runtime.dispatch('provider.set', { id: 'local', protocol: 'openai-chat', url, key: 'fixture', modelId: 'fixture' });
  await runtime.dispatch('model.use', { modelId: 'fixture' });
  const { id } = await runtime.dispatch('session.new', {
    name: 'Fixture', permissionMode: 'full', workspace: runtime.snapshot().defaultWorkspaceId,
  });
  await runtime.dispatch('message.send', { session: id, text: 'Touch the probe.' });
  const signal = AbortSignal.timeout(30_000);
  for (;;) {
    const session = await runtime.dispatch('session.show', { id });
    if (session.turns.length && !session.activeTurnId) {
      const tool = session.turns[0].steps.flatMap(step => step.tools ?? []).find(t => t.name === 'probe_touch');
      assert.equal((tool?.completion ?? tool?.result)?.summary?.growthView?.view, 'message');
      return id;
    }
    await delay(50, undefined, { signal });
  }
}

async function desktop() {
  const assert = require('node:assert/strict');
  const { once } = require('node:events');
  const { setTimeout: delay } = require('node:timers/promises');
  const { app, BrowserWindow } = require('electron');
  const created = once(app, 'browser-window-created');
  void import(process.env.PROBE_DESKTOP);
  const [, primary] = await created;
  const run = (src, win = primary) => win.webContents.executeJavaScript(src, true);
  const until = async check => {
    for (let i = 0; i < 160; i++) {
      if (await check()) return;
      await delay(75);
    }
    throw new Error('Timed out while checking Growth views\n' + await run('document.body.innerText.slice(0, 1000)'));
  };
  const element = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
  const click = async (selector, win) => {
    await until(() => run('!!' + element(selector), win));
    await run(element(selector) + '.click()', win);
  };
  const launch = surface => click('button[aria-label="Probe-' + surface + '"]');
  let count = 1;
  async function verify(surface, win = primary) {
    const selector = '.growth-module[data-growth=probe][data-view=' + surface + '][data-surface=' + surface +
      '] button[data-probe=' + surface + ']';
    const button = element(selector);
    await until(() => run(button + '?.offsetWidth > 0', win));
    if (surface === 'message') {
      const result = JSON.parse(await run(button + '.dataset.result', win));
      assert.deepEqual(result.value, { count: 1 });
      assert.deepEqual(JSON.parse(result.text), result.value);
    }
    await click(selector, win);
    // Neither mounting nor focusing a view should replay the operation.
    const expected = String(++count);
    await until(() => run(button + '?.textContent', win).then(value => value === expected));
    console.log('Verified Growth view', surface);
  }
  async function openWindow() {
    await launch('window');
    await until(() => BrowserWindow.getAllWindows().length === 2);
    const child = BrowserWindow.getAllWindows().find(win => win !== primary);
    await verify('window', child);
    assert.equal(await run('document.title', child), 'Probe-window');
    assert.ok(await run('typeof window.mokrew==="undefined" && typeof require==="undefined" && window.open("about:blank","nested")===null', child));
    await launch('window');
    await delay(100);
    assert.equal(BrowserWindow.getAllWindows().length, 2);
    return child;
  }
  async function checkFileTabs() {
    await click('#activity [data-rail-view=files]');
    const active = name => until(() => run(element('[data-window=editor] [data-probe=editor]') +
      '?.dataset.path?.endsWith(' + JSON.stringify(name) + ')'));
    for (const name of ['one.probe', 'two.probe']) {
      await click('.file-row[aria-label="' + name + '"]');
      await active(name);
    }
    assert.equal(await run(`document.querySelectorAll('[data-editor-tabs] .title[title$=".probe"]').length`), 2);
    await click('[data-editor-tabs] .title[title$="one.probe"]');
    await active('one.probe');
    await verify('editor');
    console.log('Verified file associations and distinct editor tabs.');
  }
  await once(primary.webContents, 'did-finish-load');
  await click('[data-session="' + process.env.PROBE_SESSION + '"] .tree-label');
  await verify('message');
  assert.equal(await run('!!document.querySelector("button[aria-label=Probe-message]")'), false);
  await click('#activity [data-rail-view=growth]');
  await until(() => run('!document.querySelector("[data-window=session]") && globalThis.disposedViews?.message === 1'));
  await click('#activity [data-rail-view=session]');
  // The restored card still shows the original receipt. The next click also checks for unexpected calls.
  await verify('message');
  for (const surface of ['panel', 'sidebar', 'bottom', 'editor', 'floating']) {
    await launch(surface);
    await verify(surface);
    if (surface === 'editor') await checkFileTabs();
  }
  const child = await openWindow();
  const closed = once(child, 'closed');
  child.close();
  await closed;
  await until(() => run('globalThis.disposedViews?.window === 1'));
  const reopened = await openWindow();
  await click('.account-rail-button');
  await click('[data-management-focus=module-growths]');
  await click('.management-growths [data-growth=probe] .environment-actions button:last-child');
  await click('.growth-preview .primary-button');
  await until(() => reopened.isDestroyed());
  await until(() => run('!document.querySelector("[data-probe],button[aria-label=Probe-window]")'));
  assert.equal(await run('globalThis.disposedViews.window'), 2);
  app.exit(0);
}

const dir = mkdtempSync(join(tmpdir(), 'growth-views-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(dir, 'project');
const model = createServer(async (req, res) => {
  const chunks = [];
  for await (const chunk of req) chunks.push(chunk);
  const body = JSON.parse(Buffer.concat(chunks).toString());
  const call = body.tools?.some(t => t.function.name === 'probe_touch') && body.messages.at(-1).role === 'user';
  const delta = call ? { tool_calls: [{ index: 0, id: 'probe-call', type: 'function',
    function: { name: 'probe_touch', arguments: '{}' } }] } : { content: 'Done' };
  const frames = [{ choices: [{ delta }] }, { choices: [{ delta: {}, finish_reason: call ? 'tool_calls' : 'stop' }] }];
  res.writeHead(200, { 'content-type': 'text/event-stream' });
  res.end(frames.map(frame => 'data: ' + JSON.stringify(frame) + '\n\n').join('') + 'data: [DONE]\n\n');
});
let host;
try {
  model.listen(0, '127.0.0.1');
  await once(model, 'listening');
  mkdirSync(process.env.MOKREW_DEFAULT_WORKSPACE_DIR);
  for (const name of ['one.probe', 'two.probe']) writeFileSync(join(process.env.MOKREW_DEFAULT_WORKSPACE_DIR, name), name);
  host = await Host.open(join(dir, 'profile'), { port: 0 });
  const path = join(dir, 'probe');
  createProbe(path);
  const { evidence } = await host.runtime.dispatch('growth.inspect', { path });
  await host.runtime.dispatch('growth.install', { path, evidence, trust: true });
  const session = await createConversation(host.runtime, 'http://127.0.0.1:' + model.address().port + '/v1');
  // A run-specific coordination port lets the desktop find only this test's local host.
  const port = String(model.address().port);
  await new Promise(resolve => model.close(resolve));
  const env = { ...process.env, MOKREW_DATA_DIR: host.runtime.store.directory, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '',
    MOKREW_TEST_RUNTIME_LOCK_PORT: port, MOKREW_ONBOARDING: '0', PROBE_SESSION: session,
    PROBE_DESKTOP: new URL('../dist/tree/desktop.js', import.meta.url).href };
  delete env.ELECTRON_RUN_AS_NODE;
  const driver = join(dir, 'driver.cjs');
  writeFileSync(driver, '(' + desktop.toString() + ')().catch(error => { console.error(error); require("electron").app.exit(1) })');
  const child = spawn(electron, [driver, '--headless', '--disable-gpu', '--user-data-dir=' + join(dir, 'chromium')],
    { env, stdio: 'inherit', timeout: 60_000 });
  const [exit] = await once(child, 'exit');
  assert.equal(exit, 0);
  assert.equal(host.runtime.snapshot().extensions.entries.some(item => item.id === 'probe'), false);
  console.log('Verified all Growth views, native close, reopen and deactivation.');
} finally {
  if (model.listening) model.close();
  model.closeAllConnections();
  await host?.close();
  rmSync(dir, { recursive: true, force: true });
}
