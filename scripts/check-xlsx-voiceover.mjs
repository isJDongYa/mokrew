import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { pathToFileURL } from 'node:url';
import { checkXlsxVoiceOver, xlsxVoiceOverFixtures } from './check-xlsx-voiceover-desktop.mjs';

assert.equal(process.platform, 'darwin');
assert.ok(process.env.MOKREW_VOICEOVER_SIGNAL_DIR);
const bundle = resolve(process.argv[2] ?? 'release/mokrew.app');
const tree = join(bundle, 'Contents/Resources/app');
const fixtureRoot = resolve(process.argv[3] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/xlsx');
const { Host } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/transport.js')).href);
const scratch = mkdtempSync(join(tmpdir(), 'mokrew-xlsx-voiceover-'));
const profile = join(scratch, 'profile');
const project = join(scratch, 'VoiceOver fixtures');
const capture = resolve(process.env.MOKREW_VOICEOVER_SIGNAL_DIR);
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = project;
mkdirSync(project);
for (const fixture of xlsxVoiceOverFixtures) copyFileSync(join(fixtureRoot, fixture), join(project, fixture));
const host = await Host.open(join(scratch, 'state'));
let child;
let socket;

async function until(check, description, timeout = 12_000) {
  const deadline = Date.now() + timeout;
  while (Date.now() < deadline) {
    assert.equal(child?.exitCode ?? null, null, 'mokrew exited before ' + description);
    const result = await check();
    if (result) return result;
    await delay(120);
  }
  throw new Error('Unable to ' + description);
}

try {
  child = spawn(join(bundle, 'Contents/MacOS/mokrew'), ['--remote-debugging-port=0', '--user-data-dir=' + profile], {
    env: { ...process.env, MOKREW_DATA_DIR: host.runtime.store.directory, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '' },
    stdio: ['ignore', 'ignore', 'inherit'],
  });
  const marker = join(profile, 'DevToolsActivePort');
  const port = await until(() => existsSync(marker) && readFileSync(marker, 'utf8').split('\n')[0], 'connect to the isolated desktop');
  const page = await until(async () => {
    const reply = await fetch('http://127.0.0.1:' + port + '/json/list', { signal: AbortSignal.timeout(3000) });
    return (await reply.json()).find(target => target.type === 'page' && target.url === host.address.url + '/');
  }, 'find the real mokrew renderer');
  socket = new WebSocket(page.webSocketDebuggerUrl);
  await once(socket, 'open');
  let counter = 0;
  function call(method, params) {
    const id = ++counter;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => { socket.removeEventListener('message', receive); reject(new Error(method + ' timed out')); }, 8000);
      function receive(event) {
        const message = JSON.parse(event.data);
        if (message.id !== id) return;
        socket.removeEventListener('message', receive);
        clearTimeout(timer);
        if (message.error) reject(new Error(message.error.message));
        else resolve(message.result);
      }
      socket.addEventListener('message', receive);
      socket.send(JSON.stringify({ id, method, params }));
    });
  }
  async function evaluate(expression) {
    const response = await call('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true });
    if (response.exceptionDetails) throw new Error(response.exceptionDetails.exception?.description ?? response.exceptionDetails.text);
    return response.result.value;
  }
  const ui = selector => 'document.querySelector(' + JSON.stringify(selector) + ')';
  const hit = async (description, selector) => {
    await until(() => evaluate('Boolean(' + ui(selector) + ')'), description);
    await evaluate(ui(selector) + '.click()');
  };
  const activeDocument = () => evaluate(`JSON.parse(${ui('[data-view=document] .tab[data-active=true]')}.dataset.tabKey)[1]`);
  const file = name => '.file-row[aria-label=' + JSON.stringify(name) + ']';
  const dockMode = label => '[role=menuitem][aria-label=' + JSON.stringify(label) + ']';
  const toggleMax = async enable => {
    await hit('open editor dock menu', '[data-window=editor] .dock-nav-menu');
    await hit('set editor dock size', dockMode(enable ? '最大化' : '取消最大化'));
  };
  const openOffice = async (name, surface) => {
    await hit('open the synthetic workbook from Files', file(name));
    await until(() => evaluate('Boolean(' + ui(surface) + ')'), 'render the workbook grid');
    await toggleMax(true);
  };
  const saveDocument = async () => {
    const id = await activeDocument();
    await hit('save the native spreadsheet update', '.office-quick-actions button[aria-label="保存"]:not(:disabled)');
    await until(async () => !(await host.runtime.dispatch('document.status', { id })).dirty, 'commit the spreadsheet to disk');
  };
  const reopenSavedOffice = async (name, surface) => {
    const id = await activeDocument();
    await toggleMax(false);
    const title = '.tab button.title[aria-label=' + JSON.stringify(name) + ']';
    await hit('close the native spreadsheet', title + ' ~ .tab-close');
    await until(() => evaluate('!' + ui(title)), 'close the document tab');
    await host.runtime.dispatch('document.discard', { id });
    await openOffice(name, surface);
    assert.notEqual(await activeDocument(), id);
  };
  const pressEnter = (selector, value) => evaluate(`(() => {
    const input = ${ui(selector)};
    input.focus();
    input.value = ${JSON.stringify(value)};
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
  })()`);
  const gridValue = (_sheet, address, expected) => {
    const selector = 'td[data-cell=' + JSON.stringify(address) + ']';
    return until(() => evaluate(ui(selector) + '?.textContent.trim()===' + JSON.stringify(expected)), 'display ' + address);
  };
  const shot = async name => {
    const { data } = await call('Page.captureScreenshot', { format: 'png' });
    writeFileSync(join(capture, name + '.png'), Buffer.from(data, 'base64'));
  };
  await hit('open the workspace file tree', '#activity [data-rail-view="files"]');
  await checkXlsxVoiceOver({ openOffice, reopenSavedOffice, saveDocument, hit, pressEnter, evaluate,
    until, ui, project, gridValue, shot, desktopPid: child.pid,
    passed: id => console.log('Checklist UI ' + id) });
} finally {
  socket?.close();
  if (child && child.exitCode === null && child.signalCode === null) {
    const stopped = once(child, 'exit');
    child.kill();
    await stopped;
  }
  await host.close();
  rmSync(scratch, { recursive: true, force: true });
}
