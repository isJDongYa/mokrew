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
import { spawn as pty } from 'node-pty';
import { terminalStartupTimeout, tuiScreen } from '../scripts/tui-screen.mjs';
import assert from 'node:assert/strict';
import { execFile, spawn } from 'node:child_process';
import { randomBytes } from 'node:crypto';
import { once } from 'node:events';
import { mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { promisify } from 'node:util';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { accountSiteOrigin, canonicalAccountOrigin } from '../dist/tree/node_modules/@mokrew/contracts/dist/account.js';
import { Account } from '../dist/tree/node_modules/@mokrew/growth.account/dist/index.js';
import { AccountService } from '../dist/tree/node_modules/@mokrew/growth.account/dist/service.js';
import { accountMethods, accountPolicyLinks, accountRecoveryUrl, accountSecurityUrl, say } from '../dist/tree/node_modules/@mokrew/workbench/dist/workbench-ui.js';
import { stageLocalLaunchers } from '../scripts/local-launchers.mjs';

const run = promisify(execFile);
const id = 'MOKREW_ABCD-2345';
const avatar = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAABklEQVR4nGNgAAAAAgABSK+kcQAAAABJRU5ErkJggg==', 'base64');
const expires = { policy_confirmed: true, token_type: 'Bearer', expires_in: 900 };
const token = () => randomBytes(32).toString('base64url');

test('all launchers use the canonical site and saved credentials stay bound to their origin', async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-launchers-'));
  t.after(() => rmSync(folder, { recursive: true, force: true }));
  for (const platform of ['darwin', 'win32', 'linux']) {
    for (const file of stageLocalLaunchers(folder, 'test-app', platform)) {
      assert.doesNotMatch(readFileSync(file, 'utf8'), /MOKREW_ACCOUNT_ORIGIN|workers\.dev/);
    }
  }
  assert.equal(canonicalAccountOrigin, 'https://mokrew.com');
  assert.equal(accountSiteOrigin(canonicalAccountOrigin + '/'), canonicalAccountOrigin);
  assert.equal(accountSiteOrigin('http://localhost:8787'), 'http://localhost:8787');
  const profile = { id, name: 'Device user' };
  const data = { account: { origin: canonicalAccountOrigin, profile, credential: 'saved' } };
  const store = { read: () => data, write: update => update(data) };
  const service = {
    origin: canonicalAccountOrigin, profile: async () => ({ profile }),
    refresh: async () => ({ refresh: token(), access: token(), expiresAt: Date.now() + 60_000 }),
  };
  const account = new Account(store, { get: token, put() {} }, service);
  t.after(() => account.close());
  assert.equal((await account.refresh()).state, 'signed-in');
  assert.equal(data.account.origin, canonicalAccountOrigin);
  for (const origin of ['http://localhost:8787', 'https://unrelated.example']) {
    const other = new Account(store, { get: () => assert.fail('cross-origin credential read') }, { origin });
    assert.equal(other.snapshot().state, 'signed-out');
    other.close();
  }
});

test('account links are localized and never accept origins with credentials or injected paths', () => {
  for (const [locale, expected] of [['zh-CN','zh-CN'], ['en-US','en'], ['de','en']]) {
    assert.deepEqual(accountPolicyLinks('https://mokrew.com', locale).map(item => item.url),
      ['https://mokrew.com/terms?lang=' + expected, 'https://mokrew.com/privacy?lang=' + expected]);
    assert.equal(accountSecurityUrl(canonicalAccountOrigin, locale), 'https://mokrew.com/account/security?lang=' + expected);
    assert.equal(accountRecoveryUrl(canonicalAccountOrigin, locale, 'ABCD-2345'),
      'https://mokrew.com/forgot-password?next=activate-ABCD-2345&lang=' + expected);
  }
  assert.throws(() => accountPolicyLinks('https://user@mokrew.com', 'en'));
  assert.throws(() => accountPolicyLinks('https://mokrew.com/other', 'en'));
  assert.throws(() => accountSecurityUrl('https://user@mokrew.com', 'en'));
  assert.throws(() => accountSecurityUrl('https://mokrew.com/other', 'en'));
  assert.throws(() => accountRecoveryUrl('https://user@mokrew.com', 'en', 'ABCD-2345'));
});

test('password sign-in stays on the website and is advertised only when supported', async () => {
  for (const password_login of [undefined, false, 'true', true]) {
    const service = new AccountService(canonicalAccountOrigin, { request: async (url, init) => {
      assert.equal(url.href, 'https://mokrew.com/api/oauth/device/code');
      assert.deepEqual([...init.body.keys()].sort(), ['client_id', 'device_name']);
      return Response.json({ password_login, sign_in_methods: ['email', 'phone', 'github', 'google'],
        device_code: token(), user_code: 'ABCD-2345', expires_in: 60,
        verification_uri: 'https://mokrew.com/activate', verification_uri_complete: 'https://mokrew.com/activate?user_code=ABCD-2345' });
    } });
    const { authorization } = await service.begin(new AbortController().signal);
    assert.equal(authorization.browserUrl, 'https://mokrew.com/activate?user_code=ABCD-2345');
    assert.equal(accountMethods(authorization.methods, key => say('en-US', key), authorization.passwordLogin),
      (password_login === true ? 'Email and password · ' : '') + 'Email code · SMS code · GitHub · Google');
  }
});

test('a missing or expired confirmation requires a new sign-in without retaining an offline profile', async t => {
  for (const reply of [() => Response.json({ error: 'policy_required' }, { status: 403 }),
    () => Response.json({ token_type: 'Bearer', expires_in: 900, access_token: token(), refresh_token: token() })]) {
    const service = new AccountService(canonicalAccountOrigin, { request: async () => reply() });
    const data = { account: { origin: service.origin, credential: 'test-id', profile: { id, name: 'Old login' } } };
    const removed = [];
    const account = new Account({ read: () => data, write: update => update(data) },
      { get: token, remove: value => removed.push(value), put: () => assert.fail('unconfirmed refresh saved') }, service);
    t.after(() => account.close());
    const result = await account.refresh();
    assert.deepEqual(result, { state: 'signed-out', website: service.origin, issue: 'policy' });
    assert.deepEqual(removed, ['test-id']);
    assert.equal(data.account, undefined);
    await assert.rejects(service.poll(token(), new AbortController().signal), { code: 'policy_required' });
  }
});

async function eventually(read, description) {
  const signal = AbortSignal.timeout(35_000);
  for (;;) {
    const found = await read();
    if (found) return found;
    await delay(40, undefined, { signal }).catch(error => { throw new Error(description, { cause: error }) });
  }
}

test('the local runtime shares one encrypted device credential across CLI and GUI clients', { timeout: 150_000 }, async t => {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-account-'));
  const root = join(folder, 'runtime');
  const coordination = createServer().listen(0, '127.0.0.1');
  await once(coordination, 'listening');
  process.env.MOKREW_TEST_RUNTIME_LOCK_PORT = String(coordination.address().port);
  await new Promise(resolve => coordination.close(resolve));
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(folder, 'workspace');
  let host;
  let cli;
  let origin;
  let available = true;
  let approved = false;
  let attempts = 0;
  let revoked = 0;
  let seen = { access_token: token(), refresh_token: token() };
  let signedIn = false;
  const device = token();
  const server = createServer(async (request, response) => {
    const chunks = [];
    for await (const chunk of request) chunks.push(chunk);
    const form = new URLSearchParams(Buffer.concat(chunks).toString());
    const reply = (status, body) => { response.writeHead(status, { 'content-type': 'application/json' }); response.end(JSON.stringify(body)) };
    if (!available) { reply(503, { error: 'temporarily_unavailable' }); return }
    switch (request.url) {
      case '/api/oauth/device/code':
        attempts++;
        reply(200, { password_login: true, sign_in_methods: ['email', 'github', 'google'], device_code: device, user_code: 'ABCD-2345', verification_uri: origin + '/activate',
          verification_uri_complete: origin + '/activate?user_code=ABCD-2345', expires_in: 60, interval: 1 });
        return;
      case '/api/oauth/token':
        if (form.get('grant_type') === 'refresh_token') {
          if (!signedIn || form.get('refresh_token') !== seen.refresh_token) { reply(400, { error: 'invalid_grant' }); return }
          seen = { access_token: token(), refresh_token: token() };
        } else {
          if (!approved || form.get('device_code') !== device) { reply(400, { error: 'authorization_pending' }); return }
          signedIn = true;
        }
        reply(200, { ...expires, ...seen });
        return;
      case '/api/account/me':
        if (!signedIn || request.headers.authorization !== 'Bearer ' + seen.access_token) { reply(401, { error: 'invalid_token' }); return }
        reply(200, { id, name: 'Shared account', hasAvatar: true });
        return;
      case '/api/account/avatar':
        response.writeHead(200, { 'content-type': 'image/png' });
        response.end(avatar);
        return;
      case '/api/oauth/revoke':
        if (form.get('token') === seen.refresh_token) { signedIn = false; revoked++ }
        reply(200, {});
        return;
      default:
        reply(404, { error: 'unknown' });
    }
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  origin = 'http://127.0.0.1:' + server.address().port;
  process.env.MOKREW_ACCOUNT_ORIGIN = origin;
  t.after(async () => {
    cli?.kill();
    await host?.close();
    server.closeAllConnections();
    await new Promise(resolve => server.close(resolve));
    rmSync(folder, { force: true, recursive: true });
  });
  host = await Host.open(root, { port: 0 });
  const env = { ...process.env, MOKREW_DATA_DIR: root, MOKREW_RUNTIME_URL: '', MOKREW_RUNTIME_TOKEN: '', MOKREW_CLI_CONTEXT: 'account-test' };
  const command = (...args) => run(process.execPath, ['dist/tree/cli.js', ...args, '--json'], { env, timeout: 25_000 })
    .then(({ stdout }) => JSON.parse(stdout));
  cli = spawn(process.execPath, ['dist/tree/cli.js', 'login', '--no-browser', '--json'], { env, stdio: ['ignore', 'pipe', 'pipe'] });
  let output = '', instructions = '';
  let exitCode;
  cli.stdout.on('data', chunk => { output += chunk });
  cli.stderr.on('data', chunk => { instructions += chunk });
  const exited = once(cli, 'exit');
  void exited.then(([code]) => { exitCode = code });
  await eventually(() => {
    assert.equal(exitCode, undefined, instructions);
    return instructions.includes('ABCD-2345');
  }, 'CLI printed the authorization code');
  assert.match(instructions, /\/activate/u);
  assert.ok(instructions.includes(origin + '/terms?lang=zh-CN'));
  assert.ok(instructions.includes(origin + '/privacy?lang=zh-CN'));
  assert.match(instructions, /确认协议/u);
  assert.ok(instructions.includes('邮箱 + 密码 · 邮箱验证码 · GitHub · Google'));
  assert.doesNotMatch(instructions, /短信/u);
  assert.doesNotMatch(instructions, new RegExp(device));
  const dispatch = (action, entry = 'web') => host.runtime.dispatch(action, {}, undefined, entry);
  const shared = await dispatch('account.login', 'desktop');
  assert.equal(shared.authorization.code, 'ABCD-2345');
  assert.deepEqual(shared.authorization.methods, ['email', 'github', 'google']);
  assert.equal(shared.authorization.passwordLogin, true);
  assert.equal(attempts, 1);
  approved = true;
  assert.equal((await exited)[0], 0, instructions);
  assert.equal(JSON.parse(output).profile.id, id);
  const observed = await dispatch('account.status', 'tui');
  assert.equal(observed.profile.id, id);
  assert.equal(host.runtime.snapshot().account.profile.id, id);
  assert.deepEqual(await dispatch('account.avatar'), { mime: 'image/png', data: avatar.toString('base64') });
  assert.equal((await command('status')).account.profile.id, id);
  const { stdout: signedInInfo } = await run(process.execPath, ['dist/tree/cli.js', 'login', '--no-browser'], { env, timeout: 25_000 });
  assert.ok(signedInInfo.includes(origin + '/account/security?lang=zh-CN'));
  assert.equal(attempts, 1);
  const saved = host.runtime.store.read().account;
  assert.equal(readdirSync(join(host.runtime.store.paths.credentials, 'entries')).length, 1);
  assert.doesNotMatch(JSON.stringify(host.runtime.snapshot()), new RegExp(seen.refresh_token));
  assert.doesNotMatch(JSON.stringify(saved), new RegExp(seen.refresh_token));
  const action = async name => fetch(new URL('/api/action', host.address.url), {
    method: 'POST', headers: { authorization: 'Bearer ' + host.token, 'x-mokrew-ssh-relay': '1', 'content-type': 'application/json' },
    body: JSON.stringify({ action: name }),
  });
  assert.equal((await action('account.status')).status, 403);
  assert.equal((await action('account.devices')).status, 403);
  assert.equal((await (await action('runtime.snapshot')).json()).result.account, undefined);

  await host.close();
  host = await Host.open(root, { port: 0 });
  await eventually(async () => (await dispatch('account.status')).state === 'signed-in', 'the restarted runtime restored the account');
  assert.equal(host.runtime.store.read().account.credential, saved.credential);
  assert.equal(readdirSync(join(host.runtime.store.paths.credentials, 'entries')).length, 1);
  available = false;
  assert.equal((await dispatch('account.refresh')).state, 'offline');
  assert.equal((await dispatch('account.status')).profile.id, id);
  available = true;
  assert.equal((await dispatch('account.refresh')).state, 'signed-in');
  assert.equal((await command('logout')).state, 'signed-out');
  assert.equal(revoked, 1);
  assert.equal((await dispatch('account.status', 'desktop')).state, 'signed-out');
  assert.deepEqual(readdirSync(join(host.runtime.store.paths.credentials, 'entries')), []);

  approved = false;
  const terminal = pty(process.execPath, ['dist/tree/cli.js', 'tui'], { cols: 110, rows: 32, name: 'xterm-256color', env });
  const screen = tuiScreen(terminal, 110, 32);
  try {
    const started = performance.now();
    await screen.wait(frame => frame.includes('F2 页面') && frame.includes('未登录'), 'TUI online', terminalStartupTimeout);
    t.diagnostic('Account TUI ready in ' + Math.round(performance.now() - started) + ' ms');
    terminal.write(':login\r');
    await screen.wait(frame => frame.includes('ABCD-2345') && frame.includes('/activate')
      && frame.includes('/terms?lang=zh-CN') && frame.includes('/privacy?lang=zh-CN'), 'TUI displays local device instructions');
    assert.ok(!screen.text().includes(device));
    approved = true;
    await screen.wait(frame => frame.includes('Shared account'), 'TUI observes sign-in');
    terminal.write('\x1b');
    await screen.wait(frame => frame.includes('Shared account') && !frame.includes('登录'), 'TUI closes the sign-in dialog');
    terminal.write(':logout\r');
    await screen.wait(frame => frame.includes('退出登录'), 'Confirm TUI sign-out');
    terminal.write('\x1b[B\r');
    await screen.wait(frame => frame.includes('未登录'), 'Account signs out in TUI');
    assert.equal(revoked, 2);
    assert.equal((await command('status')).account.state, 'signed-out');
  } finally {
    screen.dispose();
    if (!screen.exited) terminal.kill();
  }
});
