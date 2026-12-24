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
import { createHash } from 'node:crypto';
import { installed, tree as program } from './document-check.mjs';
import assert from 'node:assert/strict';
import { execFile, execFileSync, spawn } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:net';
import { createServer as createHttpServer } from 'node:http';
import { tmpdir, userInfo } from 'node:os';
import { join, resolve } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { promisify } from 'node:util';
import { spawn as pty } from 'node-pty';
import { tuiScreen } from './tui-screen.mjs';

const run = promisify(execFile);
const ssh = process.env.MOKREW_FIXTURE_SSH ?? '/usr/bin/ssh';
const sshd = process.env.MOKREW_FIXTURE_SSHD ?? '/usr/sbin/sshd';
const keygen = process.env.MOKREW_FIXTURE_SSH_KEYGEN ?? '/usr/bin/ssh-keygen';
const mac = process.platform === 'darwin';
const chrome = process.env.MOKREW_CHROME ?? (mac ? '/Applications/Google Chrome.app/Contents/MacOS/Google Chrome' : '/usr/bin/google-chrome');
const electron = process.env.MOKREW_TEST_ELECTRON ?? resolve('node_modules/electron/dist',
  mac ? 'Electron.app/Contents/MacOS/Electron' : 'electron');
const { connectLocal } = await installed('tree/dist/transport.js');
const cli = join(program, 'cli.js');
const scratch = mkdtempSync(join(tmpdir(), 'mokrew-ssh-'));
const shellQuote = value => "'" + value.replaceAll("'", "'\\''") + "'";
const running = [];
const reserved = new Set();

async function freePort() {
  for (;;) {
    const server = createServer().listen(0, '127.0.0.1');
    await once(server, 'listening');
    const port = String(server.address().port);
    await new Promise(resolve => server.close(resolve));
    if (reserved.has(port)) continue;
    reserved.add(port);
    return port;
  }
}

async function until(operation, description, timeout = 20_000) {
  let last;
  const deadline = Date.now() + timeout;
  while (Date.now() < deadline) {
    try { const result = await operation(); if (result) return result } catch (error) { last = error }
    await delay(80);
  }
  throw new Error('未能验证 ' + description, { cause: last });
}

function child(executable, args, env) {
  const process = spawn(executable, args, { env, stdio: ['ignore', 'ignore', 'pipe'] });
  let error = '';
  process.stderr.on('data', text => { error = (error + text).slice(-6000) });
  const exited = once(process, 'exit');
  running.push(async () => {
    if (process.exitCode === null && process.signalCode === null) process.kill();
    if (!await Promise.race([exited.then(() => true), delay(2500, false, { ref: false })])) {
      process.kill('SIGKILL');
      await exited;
    }
    // Chrome helpers can keep the inherited pipe open after the browser exits.
    process.stderr.destroy();
  });
  return { process, error: () => error };
}

function terminal(args, env) {
  const instance = pty(process.execPath, [cli, ...args], { env, name: 'xterm-256color', rows: 35, cols: 120 });
  let output = '';
  instance.onData(chunk => { output = (output + chunk).slice(-10_000) });
  const exited = new Promise(resolve => instance.onExit(resolve));
  const screen = tuiScreen(instance, 120, 35);
  running.push(() => { screen.dispose(); instance.destroy() });
  return { instance, exited, output: () => output, screen };
}

async function browser(executable, flags, name, env) {
  const profile = join(scratch, name);
  const host = child(executable, [
    '--headless', '--disable-gpu', '--remote-debugging-port=0', '--user-data-dir=' + profile, ...flags,
  ], env);
  const marker = join(profile, 'DevToolsActivePort');
  const port = await until(() => {
    if (host.process.exitCode !== null) throw new Error(host.error());
    return existsSync(marker) && readFileSync(marker, 'utf8').split(/\r?\n/u)[0];
  }, name + ' 启动');
  const tab = await until(async () => {
    const pages = await fetch('http://127.0.0.1:' + port + '/json/list').then(response => response.json());
    return pages.find(page => page.type === 'page' && page.webSocketDebuggerUrl
      && (name !== 'desktop' || /^http:\/\/127\.0\.0\.1:/u.test(page.url)));
  }, name + ' 页面');
  return { ...await observePage(tab), profile, port, id: tab.id };
}

async function observePage(tab) {
  const socket = new WebSocket(tab.webSocketDebuggerUrl);
  running.push(() => socket.close());
  await once(socket, 'open', { signal: AbortSignal.timeout(8000) });
  let id = 0;
  const request = (method, params) => new Promise((resolve, reject) => {
    const number = ++id;
    const timeout = setTimeout(() => { socket.removeEventListener('message', message); reject(new Error(method + ' 超时')) }, 4000);
    function message(event) {
      const reply = JSON.parse(event.data);
      if (reply.id !== number) return;
      clearTimeout(timeout);
      socket.removeEventListener('message', message);
      if (reply.error) reject(new Error(reply.error.message));
      else resolve(reply.result);
    }
    socket.addEventListener('message', message);
    socket.send(JSON.stringify({ id: number, method, params }));
  });
  const evaluate = async expression => {
    const reply = await request('Runtime.evaluate', { expression, returnByValue: true, awaitPromise: true });
    if (reply.exceptionDetails) throw new Error(reply.exceptionDetails.exception?.description ?? reply.exceptionDetails.text);
    return reply.result.value;
  };
  return { evaluate, request };
}

async function openManager(surface) {
  await until(() => surface.evaluate('Boolean(document.querySelector(".runtime-status-button"))'), '工作台状态栏');
  await surface.evaluate('document.querySelector(".runtime-status-button").click()');
  await until(() => surface.evaluate('Boolean(document.querySelector(".runtime-ssh-form:not([hidden])"))'), '运行端 SSH 表单');
}

async function graphicalConnect(surface, remoteWorkspace, host = 'devbox', secret) {
  await openManager(surface);
  await surface.evaluate('(() => { const form = document.querySelector(".runtime-ssh-form");'
    + 'const host = form.querySelector("input"); host.value = ' + JSON.stringify(host) + ';'
    + 'host.dispatchEvent(new Event("input", { bubbles: true })); form.requestSubmit(); })()');
  if (secret) {
    await until(() => surface.evaluate('Boolean(document.querySelector(".runtime-ssh-prompt input[type=password]"))'), '图形端 SSH 密钥验证');
    await surface.evaluate('(() => { const form = document.querySelector(".runtime-ssh-prompt form");'
      + 'form.querySelector("input").value = ' + JSON.stringify(secret) + '; form.requestSubmit(); })()');
  }
  await until(() => surface.evaluate('document.querySelector("#status")?.textContent.includes(' + JSON.stringify('远程 · ' + host) + ')'
    + ' && document.body.innerText.includes(' + JSON.stringify(remoteWorkspace) + ')'), '图形端显示远端工作区');
}

async function graphicalDisconnect(surface, localWorkspace) {
  await openManager(surface);
  await surface.evaluate('Array.from(document.querySelectorAll(".runtime-actions button")).find(item => item.textContent === "断开连接").click()');
  await until(() => surface.evaluate('document.querySelector("#status")?.textContent.includes("本机")'
    + ' && document.body.innerText.includes(' + JSON.stringify(localWorkspace) + ')'), '图形端切回本机工作区');
}

async function graphicalReference(surface, name) {
  await surface.evaluate('document.querySelector(".management-header [aria-label=关闭管理中心]")?.click()');
  await until(() => surface.evaluate('Boolean(document.querySelector(".composer-attach"))'), '远端会话输入框');
  await surface.evaluate('document.querySelector(".composer-attach").click()');
  await surface.evaluate(`document.querySelector('[role=menuitem][aria-label="引用文件"]').click()`);
  const row = `[...document.querySelectorAll('.path-picker[open] .path-picker-row')].find(item => item.textContent.trim() === ${JSON.stringify(name)})`;
  await until(() => surface.evaluate(`Boolean(${row})`), '文件选择器列出远端工作区的文件');
  await surface.evaluate(`${row}.click(); document.querySelector('.path-picker-accept').click()`);
  const expected = realpathSync(join(remote.MOKREW_DEFAULT_WORKSPACE_DIR, name));
  await until(() => surface.evaluate(`[...document.querySelectorAll('.composer-attachment')].some(item =>
    item.dataset.referenceKind === 'file' && item.dataset.hint === ${JSON.stringify(expected)}
    && item.querySelector('.attachment-name')?.textContent === ${JSON.stringify(name)})`),
    '远端文件通过校验并加入草稿').catch(async error => {
      const chips = await surface.evaluate(`[...document.querySelectorAll('.composer-attachment')].map(item =>
        [item.dataset.referenceKind, item.dataset.hint, item.querySelector('.attachment-name')?.textContent])`);
      throw new Error(JSON.stringify({name, chips}), {cause: error});
    });
}

async function checkOAuth(local, address) {
  const callback = new URL('/api/mcp/oauth/callback', address);
  let base = '';
  let exchanges = 0;
  const service = createHttpServer(async (request, response) => {
    const reply = data => response.writeHead(200, { 'content-type': 'application/json' }).end(JSON.stringify(data));
    try {
      if (request.url === '/.well-known/oauth-protected-resource/mcp') {
        return reply({ resource: base + '/mcp', authorization_servers: [base] });
      }
      if (request.url === '/.well-known/oauth-authorization-server') {
        return reply({ issuer: base, authorization_endpoint: base + '/authorize', token_endpoint: base + '/token',
          registration_endpoint: base + '/register', response_types_supported: ['code'], code_challenge_methods_supported: ['S256'],
          token_endpoint_auth_methods_supported: ['none'] });
      }
      const chunks = [];
      for await (const chunk of request) chunks.push(chunk);
      const body = Buffer.concat(chunks).toString();
      if (request.url === '/register') return reply({ ...JSON.parse(body), client_id: 'ssh-oauth-fixture' });
      if (request.url === '/token') {
        const params = new URLSearchParams(body);
        assert.equal(params.get('redirect_uri'), callback.origin + callback.pathname);
        assert.equal(params.get('code'), 'fixture-code');
        exchanges += 1;
        return reply({ access_token: 'fixture-oauth-token', token_type: 'Bearer' });
      }
      response.writeHead(401, { 'www-authenticate': 'Bearer resource_metadata="' + base + '/.well-known/oauth-protected-resource/mcp"' }).end();
    } catch (error) { response.writeHead(500).end(error.message) }
  }).listen(0, '127.0.0.1');
  await once(service, 'listening');
  base = 'http://127.0.0.1:' + service.address().port;
  try {
    const scope = createHash('sha256').update('named:' + local.MOKREW_CLI_CONTEXT).digest('hex');
    const control = await connectLocal(local.MOKREW_DATA_DIR, 'cli', { scope });
    const { target } = await control.call('runtime.ssh.status');
    await control.close();
    const client = await connectLocal(local.MOKREW_DATA_DIR, 'cli', { scope, route: target.route });
    let authorization;
    try {
      await client.call('mcp.configure', { id: 'fixture-oauth', url: base + '/mcp', confirmStart: false });
      authorization = new URL((await client.call('mcp.oauth.start', { id: 'fixture-oauth' })).url);
    } finally { await client.close() }
    assert.equal(authorization.searchParams.get('redirect_uri'), callback.href);
    callback.searchParams.set('state', authorization.searchParams.get('state'));
    callback.searchParams.set('code', 'fixture-code');
    assert.equal((await fetch(callback)).status, 200);
    assert.equal(exchanges, 1);
  } finally {
    service.closeAllConnections();
    await new Promise(resolve => service.close(resolve));
  }
}

let local, remote, daemon;
const call = async (env, ...args) => JSON.parse((await run(process.execPath, [cli, ...args, '--json'], {
  env, encoding: 'utf8', timeout: 30_000,
})).stdout);
try {
  const port = await freePort();
  const bin = join(scratch, 'bin');
  mkdirSync(bin);
  const localWorkspace = 'Local SSH fixture';
  const remoteWorkspace = 'Remote SSH fixture';
  const passphrase = 'fixture-only SSH passphrase';
  local = { ...process.env, MOKREW_DATA_DIR: join(scratch, 'local'), MOKREW_DEFAULT_WORKSPACE_DIR: join(scratch, localWorkspace),
    MOKREW_TEST_RUNTIME_LOCK_PORT: await freePort(), MOKREW_CLI_CONTEXT: 'ssh-cli', MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '',
    PATH: bin + ':' + process.env.PATH };
  delete local.ELECTRON_RUN_AS_NODE;
  remote = { ...local, MOKREW_DATA_DIR: join(scratch, 'remote'), MOKREW_DEFAULT_WORKSPACE_DIR: join(scratch, remoteWorkspace),
    MOKREW_TEST_RUNTIME_LOCK_PORT: await freePort(), MOKREW_CLI_CONTEXT: 'ssh-remote' };
  for (const name of ['host', 'user']) execFileSync(keygen, ['-q', '-t', 'ed25519', '-N', '', '-f', join(scratch, name)]);
  execFileSync(keygen, ['-q', '-t', 'ed25519', '-N', passphrase, '-f', join(scratch, 'protected')]);
  const remoteCommand = join(scratch, 'remote-command');
  writeFileSync(remoteCommand, [
    '#!/bin/sh',
    ...['MOKREW_DATA_DIR', 'MOKREW_DEFAULT_WORKSPACE_DIR', 'MOKREW_TEST_RUNTIME_LOCK_PORT', 'MOKREW_RUNTIME_URL', 'MOKREW_RUNTIME_TOKEN']
      .map(key => 'export ' + key + '=' + shellQuote(remote[key])),
    'exec ' + shellQuote(process.execPath) + ' ' + shellQuote(cli) + ' --ssh-runtime',
    '',
  ].join('\n'), { mode: 0o700 });
  const config = join(scratch, 'sshd-config');
  writeFileSync(config, [
    'Port ' + port, 'ListenAddress 127.0.0.1', 'HostKey ' + join(scratch, 'host'),
    'AuthorizedKeysFile ' + join(scratch, 'user.pub') + ' ' + join(scratch, 'protected.pub'),
    'PidFile ' + join(scratch, 'sshd.pid'), 'StrictModes no', 'UsePAM no', 'PasswordAuthentication no', 'KbdInteractiveAuthentication no',
    'DisableForwarding yes', 'AllowUsers ' + userInfo().username, 'ForceCommand ' + shellQuote(remoteCommand), '',
  ].join('\n'), { mode: 0o600 });
  const clientConfig = join(scratch, 'ssh-config');
  writeFileSync(clientConfig, [
    'Host devbox', 'IdentityFile ' + join(scratch, 'user'), 'Host authbox', 'IdentityFile ' + join(scratch, 'protected'),
    'Host devbox authbox', 'HostName 127.0.0.1', 'User ' + userInfo().username, 'Port ' + port, 'IdentitiesOnly yes',
    'StrictHostKeyChecking ask',
    'GlobalKnownHostsFile /dev/null', 'UserKnownHostsFile ' + join(scratch, 'known-hosts'), '',
  ].join('\n'));
  writeFileSync(join(bin, 'ssh'), '#!/bin/sh\nexec ' + shellQuote(ssh) + ' -F ' + shellQuote(clientConfig) + ' "$@"\n', { mode: 0o700 });
  daemon = child(sshd, ['-D', '-e', '-f', config], local);
  await until(() => daemon.error().includes('Server listening'), '隔离 SSH 服务启动');

  await assert.rejects(call(local, 'connect', 'devbox'), /本机运行端未启动/);
  await assert.rejects(call(local, 'tui', 'devbox'), /用法/);
  const started = await call(local, 'start', '--port', '0');
  const first = terminal(['connect', 'devbox'], local);
  await until(() => /fingerprint|信任并继续/iu.test(first.output()), 'SSH 首次主机指纹确认');
  first.instance.write('yes\r');
  const connected = await Promise.race([first.exited, delay(20_000, { exitCode: -1 }, { ref: false })]);
  assert.equal(connected.exitCode, 0, first.output());
  const target = (await call(local, 'status')).runtime;
  assert.equal(target.host, 'devbox');
  assert.equal(target.connection, 'remote');
  assert.equal(target.pid, (await call(remote, 'status')).runtime.pid);
  assert.ok((await call(local, 'workspace', 'list')).some(item => item.name === remoteWorkspace));
  for (const surface of ['cli', 'tui', 'desktop', 'web']) {
    writeFileSync(join(remote.MOKREW_DEFAULT_WORKSPACE_DIR, surface + '-remote-reference.md'), 'Remote fixture file.\n');
  }
  const remoteReference = await call(local, 'ref', 'cli-remote-reference.md');
  assert.equal(remoteReference.path, realpathSync(join(remote.MOKREW_DEFAULT_WORKSPACE_DIR, 'cli-remote-reference.md')));
  await call(local, 'disconnect');
  assert.equal((await call(local, 'status')).runtime.connection, 'local');
  await assert.rejects(call(local, 'ref', 'cli-remote-reference.md'));
  console.log('CLI 验证了 SSH 连接和断开后文件引用随运行端切换');

  const tui = terminal(['tui'], local);
  await until(() => tui.screen.text().includes('会话树'), 'TUI 本机会话树');
  tui.instance.write(':connect devbox\r');
  await until(() => tui.screen.text().includes('远程 · devbox') && tui.screen.text().includes(remoteWorkspace), 'TUI 切换远端');
  tui.instance.write('\x1bOQ');
  await until(() => tui.screen.text().includes('✓ 会话树') && tui.screen.text().includes('设置'), 'TUI 远端页面选择');
  tui.instance.write('\x1b[B\r');
  await until(() => tui.screen.lines()[0].includes('会话首页'), 'TUI 打开远端会话首页');
  tui.instance.write('i@tui-remote-reference');
  await until(() => tui.screen.text().includes('tui-remote-reference.md'), 'TUI 匹配远端文件');
  tui.instance.write('\t');
  await until(() => tui.screen.text().includes('@tui-remote-reference.md ×'), 'TUI 校验并加入远端文件引用')
    .catch(error => { throw new Error(tui.screen.text(), { cause:error }) });
  tui.instance.write('\x1b');
  await delay(100);
  tui.instance.write(':disconnect\r');
  await until(() => tui.screen.text().includes(localWorkspace) && !tui.screen.text().includes('远程 · devbox'), 'TUI 切回本机')
    .catch(error => { throw new Error(tui.screen.text(), { cause: error }) });
  tui.instance.write(':quit\r');
  assert.equal((await Promise.race([tui.exited, delay(8000, { exitCode: -1 }, { ref: false })])).exitCode, 0, tui.output());
  console.log('TUI 验证了启动后命令面板连接、断开与退出');

  const desktop = await browser(electron, [program], 'desktop', local);
  await graphicalConnect(desktop, remoteWorkspace);
  await graphicalReference(desktop, 'desktop-remote-reference.md');
  const externalFile = join(scratch, '本机 外部文件.txt');
  writeFileSync(externalFile, 'Local desktop document.');
  await run(electron, ['--headless', '--user-data-dir=' + desktop.profile, program, '--', externalFile],
    { env: local, timeout: 12_000 });
  const localPage = await until(async () => {
    const pages = await fetch('http://127.0.0.1:' + desktop.port + '/json/list').then(response => response.json());
    return pages.find(page => page.type === 'page' && page.id !== desktop.id && page.url === new URL(started.url).href);
  }, 'SSH 桌面接收系统文件时打开本机窗口');
  const localEditor = await observePage(localPage);
  const editor = 'globalThis.monaco?.editor.getEditors().find(item => item.getDomNode()?.closest(".editorHost"))';
  await until(() => localEditor.evaluate('document.querySelector("#status")?.textContent.includes("本机") && '
    + editor + '?.getValue() === "Local desktop document."'), '从本机运行端打开外部文件');
  assert.match(await desktop.evaluate('document.querySelector("#status").textContent'), /远程 · devbox/u);
  await localEditor.evaluate(editor + '.setValue("Local unsaved file draft.")');
  const web = await browser(chrome, [started.url], 'web', local);
  await graphicalConnect(web, remoteWorkspace);
  await graphicalReference(web, 'web-remote-reference.md');
  assert.equal(await web.evaluate('location.origin'), new URL(started.url).origin);
  await graphicalDisconnect(desktop, localWorkspace);
  await until(async () => {
    const pages = await fetch('http://127.0.0.1:' + desktop.port + '/json/list').then(response => response.json());
    return pages.every(page => page.id !== localPage.id);
  }, '切回本机时交接本机文件窗口');
  await until(() => desktop.evaluate(editor + '?.getValue() === "Local unsaved file draft."'), '交接后的文件草稿仍可继续编辑');
  assert.match(await web.evaluate('document.querySelector("#status").textContent'), /远程 · devbox/u);
  await graphicalDisconnect(web, localWorkspace);
  console.log('桌面与 Web 验证了管理中心切换、原地址和各自断开');

  await graphicalConnect(web, remoteWorkspace, 'authbox', passphrase);
  await call(local, 'connect', 'devbox');
  await checkOAuth(local, started.url);
  console.log('远端 MCP 授权通过本机 Web 地址完成回调');
  await call(remote, 'stop');
  await until(async () => (await call(local, 'status')).runtime.online === false, 'CLI 保留掉线的远程目标');
  const offline = (await call(local, 'status')).runtime;
  assert.equal(offline.connection, 'remote');
  assert.equal(offline.host, 'devbox');
  await assert.rejects(call(local, 'workspace', 'list'), /已断线/);
  await until(() => web.evaluate('document.querySelector("#status")?.textContent.includes("远程 · authbox · 已断线")'),
    'Web 保留掉线的远程目标');
  await web.request('Page.reload', {});
  await until(() => web.evaluate('document.querySelector("#status")?.textContent.includes("远程 · authbox · 已断线")'
    + ' && Boolean(document.querySelector(".management-runtime"))'), '刷新后仍可管理断线的远程连接');
  await graphicalDisconnect(web, localWorkspace);
  console.log('验证了 SSH 密钥口令、远端掉线后保留目标和主动切回本机');

  await call(local, 'connect', 'devbox');
  const recovered = (await call(local, 'status')).runtime;
  assert.equal(recovered.tree, target.tree);
  assert.equal(recovered.connection, 'remote');
  assert.equal((await call(local, 'stop')).stopped, true);
  assert.equal((await call(remote, 'status')).runtime.pid, recovered.pid);
  await assert.rejects(call(local, 'status'), /本机运行端未启动/);
  console.log('mk stop 停止了本机服务，远端进程保持在线');

  const owner = terminal(['tui'], local);
  await until(() => owner.screen.text().includes(localWorkspace), 'TUI 按需启动本机运行端');
  assert.equal((await call(local, 'status')).runtime.mode, 'tui');
  owner.instance.write(':connect devbox\r');
  await until(() => owner.screen.text().includes('远程 · devbox') && owner.screen.text().includes(remoteWorkspace), '按需 TUI 连接远端');
  owner.instance.write(':quit\r');
  assert.equal((await Promise.race([owner.exited, delay(8000, { exitCode: -1 }, { ref: false })])).exitCode, 0, owner.output());
  await assert.rejects(call(local, 'status'), /本机运行端未启动/);
  assert.equal((await call(remote, 'status')).runtime.pid, recovered.pid);
  console.log('按需启动本机服务的 TUI 退出时释放 SSH 并关闭本机服务');
} catch (error) {
  if (daemon) console.error(daemon.error());
  for (const profile of [local, remote]) {
    if (!profile) continue;
    const log = join(profile.MOKREW_DATA_DIR, 'run/runtime.log');
    if (existsSync(log)) console.error(readFileSync(log, 'utf8').slice(-4000));
  }
  throw error;
} finally {
  for (const close of running.reverse()) await Promise.resolve().then(close).catch(() => {});
  if (local) await call(local, 'stop').catch(() => {});
  if (remote) await call(remote, 'stop').catch(() => {});
  rmSync(scratch, { recursive: true, force: true, maxRetries: 5 });
}
