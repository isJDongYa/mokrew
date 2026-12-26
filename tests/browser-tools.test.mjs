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
import { execFileSync, spawn } from 'node:child_process';
import { once } from 'node:events';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { test } from 'node:test';
import { Browser } from '../dist/tree/node_modules/@mokrew/growth.browser/dist/browser.js';
import { Wire } from '../dist/tree/node_modules/@mokrew/growth.browser/dist/devtools.js';
import { searchHits } from '../dist/tree/node_modules/@mokrew/growth.web.tools/dist/content.js';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';

const isolated = t => {
  const path = mkdtempSync(join(tmpdir(), 'mokrew-browser-test-'));
  t.after(() => rmSync(path, { recursive: true, force: true }));
  return path;
};

async function waitFor(check, message, milliseconds = 20_000) {
  const deadline = Date.now() + milliseconds;
  while (Date.now() < deadline) {
    const value = await check();
    if (value) return value;
    await delay(100);
  }
  assert.fail(message);
}

test('browser tool availability follows the originating client and real connection', async () => {
  const tools = new Map();
  let installed = false;
  let endpoint;
  let online = false;
  let embedded = true;
  const owner = new Browser('/unused', '/unused', { register: value => tools.set(value.name, value) },
    {}, {
      request: async () => online ? Response.json({ webSocketDebuggerUrl: endpoint }) : Response.json({}, { status: 404 }),
    }, { chromeCandidate: () => installed, chromeEndpoint: () => endpoint, hasEmbedded: () => embedded }, {}, () => {});
  try {
    const catalog = entry => [...tools.values()].filter(tool => tool.enabled?.({ entry })).map(tool => tool.name);
    assert.deepEqual(catalog('cli'), []);
    assert.deepEqual(catalog('tui'), []);
    assert.deepEqual(catalog('web'), []);
    assert.ok(catalog('desktop').includes('internal_browser_open'));
    assert.equal(owner.externalBrowsers()[0].available, false);
    installed = true;
    assert.equal(owner.externalBrowsers()[0].available, true);
    assert.deepEqual(catalog('cli'), []);
    assert.deepEqual(catalog('tui'), []);
    assert.deepEqual(catalog('web'), []);
    embedded = false;
    assert.deepEqual(catalog('desktop'), []);
    endpoint = 'ws://127.0.0.1:9222/devtools/browser';
    const probe = () => tools.get('external_browser_connect').probe({ entry: 'cli' }, AbortSignal.timeout(2000));
    assert.equal(await probe(), false);
    online = true;
    assert.equal(await probe(), true);
    online = false;
    assert.equal(await probe(), false);
  } finally { await owner.close(); }
});

test('web_search follows the saved search engine on the next call without falling back', async t => {
  const runtime = new RunningTree(isolated(t));
  const target = 'https://docs.example.test/guide';
  const clickInfo = JSON.stringify({ extra: JSON.stringify({ url: encodeURIComponent(encodeURIComponent(target)) }) });
  const sites = {
    'www.google.com': `<main id="search"><div class="tF2Cxc"><a href="https://other.test/"><h3>Other site</h3></a></div>
      <div class="tF2Cxc"><a href="/url?q=${encodeURIComponent(target)}"><h3>Guide</h3></a><div class="VwiC3b">Search excerpt</div></div></main>`,
    'www.bing.com': `<rss><channel><item><title>Guide</title><link>${target}</link><description>Search excerpt</description>
      <pubDate>${new Date().toISOString()}</pubDate></item></channel></rss>`,
    'm.baidu.com': `<article rl-link-href="https://m.baidu.com/link?url=original" data-click-info='${clickInfo}'>
      <h3>Guide</h3><div data-module="abstract">Search excerpt</div></article>`,
    'html.duckduckgo.com': `<div class="result"><a class="result__a" href="//duckduckgo.com/l/?uddg=${encodeURIComponent(target)}">Guide</a>
      <div class="result__snippet">Search excerpt</div></div>`,
  };
  const requests = [];
  let challenge;
  t.mock.method(globalThis, 'fetch', async url => {
    requests.push(url);
    assert.ok(Object.hasOwn(sites, url.hostname), 'only the selected search service receives the query');
    return new Response(challenge ?? sites[url.hostname]);
  });
  const search = () => runtime.dispatch('tool.invoke', { name: 'web_search',
    input: { query: 'typed words', site: 'example.test', period: 'week', limit: 1 } });
  try {
    for (const [engine, host, query, filter, expected] of [
      ['google', 'www.google.com', 'q', 'tbs', /^qdr:w$/u],
      ['bing', 'www.bing.com', 'q', 'filters', /^ex1:"ez2"$/u],
      ['baidu', 'm.baidu.com', 'word', 'gpc', /^stf=\d+,\d+\|stftype=1$/u],
      ['duckduckgo', 'html.duckduckgo.com', 'q', 'df', /^w$/u],
    ]) {
      if (engine !== 'google') await runtime.dispatch('settings.set', { values: { browserSearchEngine: engine } });
      const result = await search();
      assert.equal(result.value.engine, engine);
      assert.deepEqual(result.value.results.map(({ title, url, summary }) => ({ title, url, summary })),
        [{ title: 'Guide', url: target, summary: 'Search excerpt' }]);
      const address = requests.at(-1);
      assert.equal(address.hostname, host);
      assert.equal(address.searchParams.get(query), 'typed words site:example.test');
      assert.match(address.searchParams.get(filter), expected);
    }
    challenge = '<form id="challenge-form">Verification</form>';
    await assert.rejects(search(), /DuckDuckGo 搜索失败.*要求完成验证/u);
    challenge = '<noscript><meta http-equiv="refresh" content="0;url=/httpservice/retry/enablejs"></noscript>';
    await runtime.dispatch('settings.set', { values: { browserSearchEngine: 'google' } });
    await assert.rejects(search(), /Google 搜索失败.*要求 JavaScript/u);
    assert.deepEqual(requests.map(url => url.hostname), [...Object.keys(sites), 'html.duckduckgo.com', 'www.google.com']);
  } finally { await runtime.close(); }
});

test('independent web tools parse search results, follow redirects, and link large results to file_read', async t => {
  const state = isolated(t);
  const runtime = new RunningTree(join(state, 'data'));
  const fixture = createServer((req, res) => {
    if (req.url === '/redirect') { res.writeHead(302, { location: '/article' }); res.end(); return }
    if (req.url === '/missing') { res.writeHead(404); res.end(); return }
    res.writeHead(200, { 'content-type': 'text/html; charset=utf-8' });
    if (req.url === '/large') {
      res.end('<main><p>开头</p>' + '<p>Complete long paragraph.</p>'.repeat(1400) + '<p>The final paragraph remains readable.</p></main>');
      return;
    }
    res.end('<title>测试文章</title><script>excludedSecret()</script><nav>导航</nav><main><h1>文章</h1><p>正文</p>'
      + '<a href="/next">继续阅读</a><a href="mailto:ignored@example.invalid">No web address</a></main>');
  });
  fixture.listen(0, '127.0.0.1');
  await once(fixture, 'listening');
  const root = 'http://127.0.0.1:' + fixture.address().port;
  const run = (name, input) => runtime.dispatch('tool.invoke', { name, input });
  try {
    for (const entry of ['desktop', 'web', 'cli', 'tui']) {
      const names = (await runtime.dispatch('tool.catalog', {}, undefined, entry)).map(tool => tool.name);
      assert.ok(names.includes('web_search') && names.includes('web_read'));
      assert.ok(!names.includes('internal_browser_open'));
    }
    const result = await run('web_read', { urls: [root + '/redirect', root + '/missing'] });
    assert.equal(result.ok, true);
    assert.equal(result.value.pages[0].url, root + '/article');
    assert.match(result.value.pages[0].text, /文章\s+正文/u);
    assert.doesNotMatch(result.value.pages[0].text, /excludedSecret|导航/u);
    assert.deepEqual(result.value.pages[0].links, [{ url: root + '/next', title: '继续阅读' }]);
    assert.match(result.value.pages[1].error, /404/u);
    const large = await run('web_read', { url: root + '/large' });
    assert.ok(large.detailResource);
    const file = await run('file_read', { resource: large.detailResource });
    assert.equal(file.ok, true);
    assert.match(runtime.resources.bytes(large.detailResource).toString('utf8'), /The final paragraph remains readable/u);
    const hits = searchHits('<rss><channel><item><title>Example</title><link>https://example.invalid/item</link>'
      + '<description>&lt;b&gt;Example excerpt&lt;/b&gt;</description><pubDate>Tue, 01 Dec 2026 09:00:00 GMT</pubDate></item>'
      + '<item><title>Other domain</title><link>https://other.invalid</link></item></channel></rss>', 'example.invalid');
    assert.deepEqual(hits, [{ title: 'Example', url: 'https://example.invalid/item', summary: 'Example excerpt', date: '2026-12-01T09:00:00.000Z' }]);
  } finally {
    fixture.closeAllConnections();
    fixture.close();
    await runtime.close();
  }
});

const chrome = process.env.MOKREW_TEST_CHROME_EXTENSION;

function loadUnpacked(child, path) {
  const [input, output] = child.stdio.slice(3);
  return new Promise((resolve, reject) => {
    let buffer = '';
    const timer = setTimeout(() => finish(new Error('Chrome did not load the test extension')), 12_000);
    const closed = () => finish(new Error('Chrome debugging pipe closed'));
    const finish = (error, result) => {
      clearTimeout(timer);
      output.removeListener('data', read);
      output.removeListener('end', closed);
      if (error) reject(error);
      else resolve(result);
    };
    function read(chunk) {
      buffer += chunk;
      for (let end; (end = buffer.indexOf('\0')) >= 0;) {
        const message = JSON.parse(buffer.slice(0, end));
        buffer = buffer.slice(end + 1);
        if (message.id !== 1) continue;
        finish(message.error && new Error(message.error.message), message.result);
        break;
      }
    }
    output.setEncoding('utf8').on('data', read);
    output.once('end', closed);
    input.write(JSON.stringify({ id: 1, method: 'Extensions.loadUnpacked', params: { path } }) + '\0',
      error => { if (error) finish(error) });
    input.on('error', finish);
  });
}

test('real Chrome combines packaged Native Messaging with CDP for windows, tabs and groups',
  { timeout: 100_000, skip: !chrome }, async t => {
    const root = join(isolated(t), '隔离 浏览器');
    mkdirSync(root);
    const profile = join(root, 'chrome-profile');
    const home = join(root, 'user');
    mkdirSync(home);
    const previous = Object.fromEntries(['HOME', 'USERPROFILE', 'CHROME_USER_DATA_DIR', 'CHROME_CONFIG_HOME',
      'MOKREW_DEFAULT_WORKSPACE_DIR'].map(key => [key, process.env[key]]));
    process.env.HOME = home;
    if (process.platform === 'win32') {
      // Chrome must be able to resolve the default Windows profile directory
      // before it will accept the separate --user-data-dir for debugging.
      mkdirSync(join(home, 'AppData', 'Local'), { recursive: true });
      process.env.USERPROFILE = home;
    }
    process.env.CHROME_USER_DATA_DIR = profile;
    process.env.CHROME_CONFIG_HOME = join(home, '.config');
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'workspace');
    let host;
    let child;
    let nativeHost;
    let chromeError = '';
    const approval = new AbortController();
    try {
      host = await Host.open(join(root, 'mokrew'));
      const runtime = host.runtime;
      const { path, host: installedHost } = await runtime.dispatch('browser.extension.install');
      assert.match(installedHost, /^app\.mokrew\.browser\.instance\.[a-f0-9]{24}$/u);
      nativeHost = installedHost;
      assert.ok(existsSync(join(path, 'manifest.json')));
      const extension = JSON.parse(readFileSync(join(path, 'manifest.json'), 'utf8'));
      assert.equal(extension.permissions.includes('nativeMessaging'), true);
      child = spawn(chrome, ['--headless=new', '--no-first-run', '--disable-background-networking', '--disable-component-update', '--enable-logging=stderr',
        '--vmodule=launch_context*=1,native_message*=1',
        '--enable-unsafe-extension-debugging', '--remote-debugging-pipe', '--remote-debugging-port=0',
        '--user-data-dir=' + profile, 'about:blank'], {
        env: { ...process.env, CFFIXED_USER_HOME: home }, stdio: ['ignore', 'ignore', 'pipe', 'pipe', 'pipe'],
      });
      child.stderr.on('data', chunk => { chromeError = (chromeError + chunk).slice(-9000); });
      // A cold browser start can outlast the extension request's own deadline.
      const marker = join(profile, 'DevToolsActivePort');
      await waitFor(() => {
        assert.equal(child.exitCode, null, 'Chrome exited before opening its debugging port');
        return existsSync(marker) && /^\d+\r?\n/u.test(readFileSync(marker, 'utf8'));
      }, 'Chrome starts with a fresh debugging profile', 40_000);
      const loaded = await loadUnpacked(child, path);
      assert.match(loaded.id, /^[a-p]{32}$/u);
      const port = readFileSync(marker, 'utf8').split(/\r?\n/u)[0];
      const address = 'http://127.0.0.1:' + port;
      const a = await runtime.dispatch('session.new', { name: 'Chrome fixture', permissionMode: 'full' });
      const b = await runtime.dispatch('session.new', { name: 'Other' });
      const catalog = async session => (await runtime.dispatch('tool.catalog', { session })).map(tool => tool.name).filter(name => name.startsWith('external_browser_'));
      const tool = (name, input = {}, session = a.id) => runtime.dispatch('tool.invoke', { session, name: 'external_browser_' + name, input });
      assert.deepEqual(await catalog(a.id), ['external_browser_connect']);
      assert.equal((await tool('connect')).ok, true);
      await waitFor(() => runtime.snapshot().externalBrowsers[0].extension, 'Chrome Native Messaging extension is paired to the CDP instance');
      assert.ok((await catalog(a.id)).includes('external_browser_group'));
      assert.ok(!(await catalog(a.id)).includes('external_browser_connect'));
      const connectionId = 'chrome';
      async function shareTab(session, allow) {
        const requested = runtime.dispatch('tool.invoke', {
          name: 'external_browser_share', session, input: { connectionId, scope: 'tab' },
        }, approval.signal);
        void requested.catch(() => undefined);
        const popup = await waitFor(async () => {
          const pages = await fetch(address + '/json/list').then(result => result.json());
          return pages.find(page => page.url.startsWith('chrome-extension://') && page.url.includes('/share.html?request='));
        }, 'Chrome opens the Mokrew sharing confirmation');
        const wire = await Wire.connect({ debugPage: url => new WebSocket(url) }, popup.webSocketDebuggerUrl, approval.signal);
        try {
          await waitFor(async () => {
            const { result } = await wire.send('Runtime.evaluate', { expression: 'Boolean(document.querySelector("select option"))' });
            return result.value === true;
          }, 'Chrome is ready to accept a sharing decision');
          const choose = allow ? 'document.querySelector("form").requestSubmit()' : 'document.querySelector("#deny").click()';
          await wire.send('Runtime.evaluate', { expression: 'setTimeout(() => ' + choose + ', 0)' })
            .catch(error => { if (wire.connected) throw error });
          return await requested;
        } finally { wire.close(); }
      }
      const shared = (await shareTab(b.id, true)).value;
      assert.equal(shared.scope, 'tab');
      const bWindows = () => tool('list', {}, b.id).then(result => result.value.connections[0].windows);
      const sharedTab = (await bWindows()).find(item => item.id === shared.windowId).tabs[0];
      assert.equal((await tool('read', { connectionId, id: sharedTab.id }, b.id)).ok, true);
      await assert.rejects(tool('read', { connectionId, id: sharedTab.id }), /不属于/u);
      await assert.rejects(shareTab(b.id, false), /denied/u);
      assert.equal((await bWindows()).length, 1);
      const created = (await tool('window', { action: 'create', connectionId })).value;
      const windowId = created.windowId;
      const opened = (await tool('tab', { action: 'open', connectionId, windowId })).value;
      assert.ok(opened.id);
      const group = (await tool('group', { connectionId, windowId, action: 'create', title: '调研', color: 'blue',
        tabs: [created.tab.id, opened.id] })).value;
      assert.equal(group.title, '调研');
      await tool('group', { connectionId, windowId, action: 'update', groupId: group.id, collapsed: true });
      const windows = (await tool('list')).value.connections[0].windows;
      assert.equal(windows[0].groups[0].collapsed, true);
      assert.deepEqual((await bWindows()).map(window => window.id), [shared.windowId]);
      await assert.rejects(tool('group', { connectionId, windowId, action: 'ungroup', groupId: group.id }, b.id), /不属于/u);
      assert.equal((await tool('read', { connectionId, id: created.tab.id })).ok, true);
      assert.equal((await tool('screenshot', { connectionId, id: created.tab.id })).ok, true);
      await tool('group', { connectionId, windowId, action: 'ungroup', groupId: group.id });
      await tool('tab', { connectionId, action: 'close', id: opened.id });
      await tool('window', { connectionId, action: 'close', windowId });
      await runtime.dispatch('browser.external.disconnect', { browser: 'chrome' });
      assert.deepEqual(await catalog(a.id), ['external_browser_connect']);
      assert.equal((await fetch(address + '/json/version')).status, 200);
    } catch (error) {
      if (chromeError) t.diagnostic(chromeError);
      throw error;
    } finally {
      approval.abort();
      if (child?.pid && child.exitCode === null && child.signalCode === null) {
        const done = once(child, 'exit');
        child.kill();
        if (!await Promise.race([done.then(() => true), delay(2500, false)])) {
          child.kill('SIGKILL');
          await done;
        }
      }
      await host?.close();
      if (nativeHost && process.platform === 'win32') {
        const reg = join(process.env.SystemRoot, 'System32', 'reg.exe');
        for (const browser of ['Google\\Chrome', 'Chromium']) {
          execFileSync(reg, ['delete', 'HKCU\\Software\\' + browser + '\\NativeMessagingHosts\\' + nativeHost, '/f'],
            { windowsHide: true, stdio: 'ignore' });
        }
      }
      for (const [key, value] of Object.entries(previous)) {
        if (value === undefined) delete process.env[key]; else process.env[key] = value;
      }
    }
  });
