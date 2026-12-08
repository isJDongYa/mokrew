import assert from 'node:assert/strict';
import { execFileSync, spawn } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { spawn as spawnTerminal } from 'node-pty';

const bundle = resolve(process.argv[2]);
const mac = process.platform === 'darwin';
const windows = process.platform === 'win32';
const program = join(bundle, mac ? 'Contents/Resources/app' : 'resources/app');
const executable = join(bundle, mac ? 'Contents/MacOS/mokrew' : windows ? 'mokrew.exe' : 'mokrew');
const commands = ['mokrew', 'mk'];
const bin = join(bundle, mac ? 'Contents/Resources/bin' : 'bin');
assert.deepEqual(readdirSync(bin).sort(), commands.map(name => name + (windows ? '.cmd' : '')).sort());
const temp = mkdtempSync(join(tmpdir(), 'mokrew-package-test-'));
const env = { ...process.env, MOKREW_DATA_DIR: join(temp, 'state'), MOKREW_DEFAULT_WORKSPACE_DIR: join(temp, 'workspace'),
  MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '' };
delete env.ELECTRON_RUN_AS_NODE;
const cliEnv = { ...env, ELECTRON_RUN_AS_NODE: '1' };
const cli = join(program, 'cli.js');
const call = (...args) => execFileSync(executable, [cli, ...args], { env: cliEnv, encoding: 'utf8', timeout: 30_000, windowsHide: true });

async function waitFor(check, description) {
  const deadline = Date.now() + 25_000;
  let lastError;
  while (Date.now() < deadline) {
    try { const value = await check(); if (value) return value } catch (error) { lastError = error }
    await delay(100);
  }
  throw new Error(`未能验证 ${description}`, { cause: lastError });
}

async function checkTui() {
  let screen = '';
  let exit;
  const terminal = spawnTerminal(executable, [cli, 'tui'], { name: 'xterm-256color', cols: 110, rows: 35, env: cliEnv });
  terminal.onData(data => { screen += data });
  terminal.onExit(result => { exit = result });
  try {
    await waitFor(() => screen.includes('会话树') || screen.includes('Sessions'), 'mokrew tui 打开会话树');
    terminal.write('\x03');
    await waitFor(() => exit, 'TUI 退出');
    assert.equal(exit.exitCode, 0);
    if (!windows) assert.ok(screen.includes('\x1b[?1049l'), 'TUI 应恢复终端屏幕');
  } finally { if (!exit) terminal.kill() }
}

async function checkDesktop() {
  const site = createServer((_request, response) => {
    response.writeHead(200, { 'content-type': 'text/html' });
    response.end('<title>Native browser fixture</title><p>Rendered by the packaged Electron browser.</p>');
  });
  site.listen(0, '127.0.0.1');
  await once(site, 'listening');
  const fixture = 'http://127.0.0.1:' + site.address().port;
  const profile = join(temp, 'profile');
  const child = spawn(executable, ['--headless', '--disable-gpu', '--remote-debugging-port=0', '--user-data-dir=' + profile],
    { env, stdio: ['ignore', 'ignore', 'pipe'] });
  const exited = once(child, 'exit');
  let stderr = '';
  child.stderr.on('data', data => { stderr = (stderr + data).slice(-3000) });
  let socket;
  try {
    const marker = join(profile, 'DevToolsActivePort');
    const port = await waitFor(() => existsSync(marker) && readFileSync(marker, 'utf8').split(/\r?\n/u)[0], '打包应用启动');
    const page = await waitFor(async () => {
      const result = await fetch(`http://127.0.0.1:${port}/json/list`, { signal: AbortSignal.timeout(1000) });
      return (await result.json()).find(item => item.type === 'page' && /^http:\/\/127\.0\.0\.1:/u.test(item.url));
    }, '桌面运行端连接');
    socket = new WebSocket(page.webSocketDebuggerUrl);
    await once(socket, 'open', { signal: AbortSignal.timeout(8000) });
    let nextId = 0;
    function request(method, params) {
      const id = ++nextId;
      return new Promise((resolve, reject) => {
        const timeout = setTimeout(() => { socket.removeEventListener('message', respond); reject(new Error('桌面渲染超时')) }, 3000);
        function respond(event) {
          const reply = JSON.parse(event.data);
          if (reply.id !== id) return;
          clearTimeout(timeout);
          socket.removeEventListener('message', respond);
          if (reply.error) reject(new Error(reply.error.message));
          else resolve(reply.result);
        }
        socket.addEventListener('message', respond);
        socket.send(JSON.stringify({ id, method, params }));
      });
    }
    const evaluate = async expression => (await request('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true })).result?.value;
    await waitFor(() => evaluate('Boolean(document.querySelector(".composer .configure-model"))'), '桌面工作台加载');
    assert.deepEqual(await evaluate(`(async () => {
      const { token, browserHostToken } = await window.mokrew.connection();
      const headers = { authorization: 'Bearer ' + token, 'content-type': 'application/json', 'x-mokrew-entry': 'desktop' };
      const visible = async extra => {
        const response = await fetch('/api/action', { method: 'POST', headers: { ...headers, ...extra },
          body: JSON.stringify({ action: 'tool.catalog', args: { clientEntry: 'desktop' } }) });
        return (await response.json()).result.some(tool => tool.name === 'internal_browser_open');
      };
      return [await visible({}), await visible({ 'x-mokrew-desktop-host': browserHostToken })];
    })()`), [false, true], '只有通过原生宿主身份校验的桌面入口有内置工具');
    const localFile = join(temp, 'local-reference.txt');
    writeFileSync(localFile, 'Local application file reference.');
    const { root } = await request('DOM.getDocument', {});
    const { nodeId } = await request('DOM.querySelector', { nodeId: root.nodeId, selector: '.composer input[type=file]' });
    await request('DOM.setFileInputFiles', { nodeId, files: [localFile] });
    await waitFor(() => evaluate('Boolean(document.querySelector(\'.composer-attachment[data-reference-kind=file][data-hint="local-reference.txt"]\'))'),
      '桌面选择文件后保留本地路径引用');
    await evaluate('document.querySelector("[data-rail-view=browser]").click()');
    await waitFor(() => evaluate('Boolean(document.querySelector(".browser-address input"))'), '桌面打开原生浏览器 Dock');
    const openTab = async expectedCount => {
      await evaluate('document.querySelector(".browser-new-tab").click()');
      await waitFor(() => evaluate('document.querySelectorAll(".browser-tab").length === ' + expectedCount
        + ' && document.querySelector(".browser-tab[data-active=true][data-page-id] .browser-tab-name")?.textContent === "新标签页"'
        + ' && !document.querySelector(".browser-home")?.hidden'), '加号打开并选中新标签页');
    };
    await openTab(2);
    await evaluate('(() => { const box = document.querySelector(".browser-address input"); box.value = '
      + JSON.stringify(fixture) + '; box.form.requestSubmit(); })()');
    await waitFor(() => evaluate('document.querySelector(".browser-tab[data-active=true] .browser-tab-name")?.textContent.includes("Native browser fixture")'
      + ' && !document.querySelector(".browser-native")?.hidden && !document.querySelector(".browser-preview")'), '原生页面由 Electron 加载');
    const originalTab = await evaluate('document.querySelector(".browser-tab[data-active=true]").dataset.pageId');
    for (let count = 3; count <= 9; count += 1) await openTab(count);
    assert.equal(await evaluate(`(() => {
      const strip = document.querySelector('.browser-tabs');
      const close = strip.querySelector('.browser-tab[data-active=true] .tab-close');
      const { x, y, width, height } = close.getBoundingClientRect();
      return strip.scrollWidth > strip.clientWidth && close.contains(document.elementFromPoint(x + width / 2, y + height / 2));
    })()`), true, '标签溢出时新标签的关闭按钮可点击');
    await evaluate('document.querySelector(".browser-tab[data-active=true] .tab-close").click()');
    await waitFor(() => evaluate('document.querySelectorAll(".browser-tab").length === 8'), '关闭新标签页');
    await evaluate('document.querySelector(' + JSON.stringify('.browser-tab[data-page-id="' + originalTab + '"] .title') + ').click()');
    await waitFor(() => evaluate('document.querySelector(".browser-address input")?.value === ' + JSON.stringify(fixture + '/')), '切回原标签页保留原网址');
    assert.equal(await evaluate('Boolean(document.querySelector("[data-rail-view=external-browser-tabs]"))'), false);
    await evaluate('document.querySelector(".composer .configure-model").click()');
    await waitFor(() => evaluate('Boolean(document.querySelector("[data-preset-id=deepseek]"))'), '打包的提供商目录');
  } catch (error) {
    if (stderr) process.stderr.write(stderr);
    throw error;
  } finally {
    site.closeAllConnections();
    site.close();
    socket?.close();
    if (child.exitCode === null && child.signalCode === null) child.kill('SIGTERM');
    if (!await Promise.race([exited.then(() => true), delay(2500, false)])) {
      child.kill('SIGKILL');
      await exited;
    }
  }
}

try {
  const manifest = JSON.parse(readFileSync(join(program, 'package.json'), 'utf8'));
  const chromeExtension = JSON.parse(readFileSync(join(program, 'node_modules/@mokrew/growth.browser/assets/chrome-extension/manifest.json'), 'utf8'));
  assert.equal(chromeExtension.name, 'Mokrew');
  assert.ok(chromeExtension.permissions.includes('nativeMessaging'));
  assert.equal(JSON.parse(call('version', '--json')), manifest.version);
  assert.match(call('provider', '--help'), /provider link/u);
  assert.equal(JSON.parse(call('status', '--json')).state, 'offline');
  assert.match(call('tui', '--help'), /交互式终端工作台/u);
  await checkTui();
  await checkDesktop();
  console.log(`已验证 ${commands.join(' / ')}、TUI 和桌面启动。`);
} finally { rmSync(temp, { recursive: true, force: true, maxRetries: 5 }) }
