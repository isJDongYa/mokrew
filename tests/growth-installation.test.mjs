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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { openInteractiveRuntime } from '../dist/tree/node_modules/@mokrew/tree/dist/runtime-service.js';
import { createServer } from 'node:http';
import { EventEmitter, once } from 'node:events';

function fixture(t) {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-growths-'));
  let host;
  t.after(async () => {
    try { await host?.close() }
    finally { rmSync(root, { recursive: true, force: true }) }
  });
  function plugin(id, changes = {}, code = 'export function start() { return { hello(input) { return input } } }') {
    const version = changes.version ?? '1.0.0';
    const path = join(root, 'inbox', id + '-' + version);
    mkdirSync(path, { recursive: true });
    const entry = changes.entry ?? './index.mjs';
    writeFileSync(join(path, 'package.json'), JSON.stringify({ name: id, version, type: 'module', exports: entry }));
    writeFileSync(join(path, 'growth.json'), JSON.stringify({
      id, version, entry, isolation: 'process', needs: [], environment: [], dependencies: [], optionalDependencies: [],
      provides: [{ id: id + '.service', version: 1, interaction: 'call', operations: ['hello'] }], actions: ['hello'],
      tools: [id.replace(/[.-]/gu, '_') + '_hello'], toolDefinitions: [{ name: 'hello', description: 'Greet', operation: 'hello', readOnly: true }],
      ...changes,
    }));
    mkdirSync(join(path, entry, '..'), { recursive: true });
    writeFileSync(join(path, entry), code);
    return path;
  }
  const call = (op, args) => host.runtime.dispatch('growth.' + op, args);
  const install = async (path, args) => {
    const { evidence } = await call('inspect', { path });
    const report = await call('install', { path, evidence, ...args });
    return report.packages.find(p => p.evidence === evidence);
  };
  return {
    root, call, plugin, install,
    async open() {
      await host?.close();
      host = await Host.open(join(root, 'data'), { port: 0 });
      return host;
    },
  };
}

test('discovery is inert, dynamic Growths share declared Traits and removal revokes old endpoints', async t => {
  const { root, open, call, plugin, install } = fixture(t);
  const host = await open();
  const one = plugin('calendar');
  const two = plugin('agenda', { needs: [{ trait: { id: 'calendar.service', version: 1, interaction: 'call', operations: ['hello'] } }] },
    'export function start(wiring) { const api = wiring.use(wiring.declaration.needs[0].trait); return { hello: value => api.hello(value) } }');
  const scanned = await call('scan', { path: join(root, 'inbox') });
  assert.equal(scanned.candidates.length, 2);
  assert.equal(scanned.packages.some(item => item.id === 'calendar'), false);
  await assert.rejects(install(two), /需要/);
  const calendar = await install(one);
  const agenda = await install(two);
  assert.equal(agenda.running, true);
  assert.equal(await call('invoke', { growth: 'agenda', action: 'hello', input: 'ok' }), 'ok');
  assert.equal(host.runtime.tree.seed.facts().some(b => b.consumer === 'agenda' && b.provider === 'calendar'), true);
  await assert.rejects(call('disable', calendar), /需要|使用/);
  const pending = await host.runtime.tools.prepare('agenda_hello', {}, { session: { id: 'test', turns: [] }, signal: new AbortController().signal });
  await call('disable', agenda);
  await assert.rejects(pending.execute(), /退出/);
  assert.ok(!host.runtime.tools.available().some(item => item.name === 'agenda_hello'));
  await call('disable', calendar);
  assert.ok(host.runtime.tree.seed.facts().filter(b => b.provider === 'calendar').every(b => b.revoked));
  await call('enable', calendar);
  await open();
  assert.equal(await call('invoke', { growth: 'calendar', action: 'hello', input: 1 }), 1);
  await assert.rejects(call('invoke', { growth: 'agenda', action: 'hello' }), /不可用/);
  await call('uninstall', agenda);
  assert.ok(!(await call('list')).packages.some(p => p.id === 'agenda'));
});

test('version selection requires consent and a failed process update restores the working provider', async t => {
  const { call, plugin, open, install } = fixture(t);
  await open();
  const a = await install(plugin('clock'));
  const bad = plugin('clock', { version: '2.0.0' }, 'export function start() { throw Error("not ready") }');
  await assert.rejects(install(bad), /确认替换/);
  await assert.rejects(install(bad, { replace: a.evidence }), /not ready/);
  assert.equal(await call('invoke', { growth: 'clock', action: 'hello', input: 'first' }), 'first');
  const b = await install(plugin('clock', { version: '3.0.0' }, 'export function start(){return { hello: () => 3 }}'), { replace: a.evidence });
  assert.equal(await call('invoke', { growth: 'clock', action: 'hello' }), 3);
  await call('enable', { evidence: a.evidence, replace: b.evidence });
  assert.equal(await call('invoke', { growth: 'clock', action: 'hello', input: 1 }), 1);
  await assert.rejects(call('enable', { evidence: b.evidence, revision: 0 }), /刷新/);
});

async function until(runtime, check, signal) {
  const updates = new EventEmitter();
  const unsubscribe = runtime.subscribe('cli', () => updates.emit('change'));
  try {
    while (!check()) await once(updates, 'change', { signal });
  } finally { unsubscribe() }
}

test('workspace installs require an exact one-time grant and monitor changes without executing them', async t => {
  const { root, plugin, open, call } = fixture(t);
  const { runtime } = await open();
  const path = plugin('hot');
  const workspace = await runtime.dispatch('workspace.add', { path: join(root, 'inbox') });
  const session = await runtime.dispatch('session.new', { workspace: workspace.id, permissionMode: 'full' });
  const prepare = (input = 'hot-1.0.0', mode = 'full') => runtime.tools.prepare('growth_apply', { path: input },
    { session: { ...session, permissionMode: mode }, callId: 'install', turnId: 't', signal: AbortSignal.timeout(5000) });
  await assert.rejects(prepare('..'), /工作区/);
  await assert.rejects(prepare(path, 'read-only'), /只读/);
  const first = await prepare();
  assert.equal(first.confirmOnce, true);
  assert.match(first.approvalTargets[0].label, /SHA-256/);
  const edit = n => writeFileSync(join(path, 'index.mjs'), 'export function start(){return {hello: () => ' + n + '}}');
  edit(2);
  await assert.rejects(first.execute(), /摘要/);
  const second = await prepare();
  assert.notEqual(second.approvalTargets[0].value, first.approvalTargets[0].value);
  const result = await second.execute();
  assert.equal(result.value.restart, false);
  assert.equal(result.value.selected.evidence, result.value.live.evidence);
  assert.equal(result.summary, undefined);
  const invoke = () => call('invoke', { growth: 'hot', action: 'hello' });
  assert.equal(await invoke(), 2);
  edit(3);
  await until(runtime, () => runtime.snapshot().extensions.updates?.some(item => item.id === 'hot' && item.update),
    AbortSignal.timeout(10_000));
  assert.equal(await invoke(), 2);
  assert.equal((await (await prepare()).execute()).value.restart, false);
  assert.equal(await invoke(), 3);
  assert.equal(runtime.snapshot().extensions.updates, undefined);
});

for (const rollback of [false, true]) test('an approved agent installation resumes once after ' +
  (rollback ? 'startup rollback' : 'a deferred manual restart'), async t => {
  const { root, plugin, open, call } = fixture(t);
  const path = plugin('resume', { isolation: 'local', activation: ['startup'] },
    rollback ? 'export function start(){ throw new Error("failed startup") }' : undefined);
  const requests = [];
  const provider = createServer(async (req, res) => {
    const chunks = [];
    for await (const chunk of req) chunks.push(chunk);
    const body = JSON.parse(Buffer.concat(chunks));
    const title = body.messages[0]?.content?.startsWith('根据第一条消息生成会话标题');
    if (!title) requests.push(body);
    const apply = !title && requests.length === 1;
    const delta = apply ? { tool_calls: [{ index: 0, type: 'function', id: 'activate',
      function: { name: 'growth_apply', arguments: JSON.stringify({ path: 'resume-1.0.0' }) } }] } : { content: 'verified' };
    res.setHeader('content-type', 'text/event-stream');
    for (const choice of [{ delta }, { delta: {}, finish_reason: apply ? 'tool_calls' : 'stop' }]) {
      res.write('data: ' + JSON.stringify({ choices: [choice] }) + '\n\n');
    }
    res.end('data: [DONE]\n\n');
  });
  provider.listen(0, '127.0.0.1');
  await once(provider, 'listening');
  t.after(() => { provider.close(); provider.closeAllConnections() });
  const { runtime } = await open();
  const workspace = await runtime.dispatch('workspace.add', { path: join(root, 'inbox') });
  const url = 'http://127.0.0.1:' + provider.address().port + '/v1';
  await runtime.dispatch('provider.set', { id: 'local', protocol: 'openai-chat', url, key: 'test', modelId: 'fixture' });
  await runtime.dispatch('model.use', { modelId: 'fixture' });
  const { id } = await runtime.dispatch('session.new', { workspace: workspace.id, name: 'Development', permissionMode: 'full' });
  const { requestId } = await runtime.dispatch('message.send', { session: id, text: 'Develop and verify' });
  const current = () => runtime.sessions.status(requestId).turn;
  const tool = (turn = current()) => turn?.steps.at(-1)?.tools?.[0];
  const turnDeadline = () => AbortSignal.timeout(process.platform === 'win32' ? 30_000 : 10_000);
  const waitingFor = state => until(runtime, () => {
    const { receipt, turn } = runtime.sessions.status(requestId);
    assert.ok(!['complete', 'failed', 'cancelled'].includes(receipt.state), 'turn ended before ' + state);
    return turn?.status === 'waiting' && tool(turn)?.state === state;
  }, turnDeadline());
  await waitingFor('permission');
  assert.equal(tool().authorization.once, true);
  const accept = () => runtime.dispatch('approval.resolve', { sessionId: id, turnId: current().id,
    callId: tool().id, approvalId: tool().authorization.id, decision: 'allow' });
  writeFileSync(join(path, 'readme.txt'), 'updated between inspection and confirmation');
  await assert.rejects(accept(), /目标已变化/);
  assert.equal((await call('list')).restart, false);
  await accept();
  await waitingFor('done');
  assert.equal(current().status, 'waiting');
  assert.equal(tool().result.summary.growthRestart, 'resume');
  assert.equal((await runtime.dispatch('message.observe', { id: requestId })).waitingForRestart, true);
  assert.equal((await call('list')).restart, true);
  assert.equal(requests.length, 1);
  const turnId = current().id;
  const resumed = (await open()).runtime;
  assert.equal(resumed.snapshot().resumedGrowthSession, id);
  const { turn } = await resumed.dispatch('message.wait', { requestId }, turnDeadline());
  assert.equal(turn.id, turnId);
  assert.equal(turn.status, 'complete');
  assert.equal(turn.steps[0].tools[0].result.ok, !rollback);
  assert.equal(requests.length, 2);
  assert.equal(requests[1].tools.some(item => item.function.name === 'resume_hello'), !rollback);
  assert.equal((await call('list')).restart, false);
  assert.equal((await open()).runtime.snapshot().resumedGrowthSession, undefined);
  assert.equal(requests.length, 2);
});

test('desktop restart is owner-only, deferrable and bound to the confirmed selection', async t => {
  const { root, plugin } = fixture(t);
  const reservation = createServer();
  reservation.listen(0, '127.0.0.1');
  await once(reservation, 'listening');
  const env = { MOKREW_DATA_DIR: join(root, 'desktop'), MOKREW_RUNTIME_URL: '', MOKREW_TEST_RUNTIME_LOCK_PORT: String(reservation.address().port) };
  await new Promise(resolve => reservation.close(resolve));
  const saved = { ...process.env };
  Object.assign(process.env, env);
  let desktop, observer;
  try {
    desktop = await openInteractiveRuntime('desktop');
    observer = await openInteractiveRuntime('desktop');
    assert.equal(observer.prepareGrowthRestart, undefined);
    await observer.close();
    const install = async id => {
      const path = plugin(id, { isolation: 'local', activation: ['startup'] });
      const { evidence } = await desktop.client.call('growth.inspect', { path });
      const report = await desktop.client.call('growth.install', { path, evidence, trust: true });
      return desktop.prepareGrowthRestart(report.revision);
    };
    const deferred = await install('later');
    assert.deepEqual(deferred.ids, ['later']);
    const pending = (await desktop.client.call('growth.list')).packages.find(item => item.id === 'later');
    assert.ok(pending.selected && !pending.live);
    const approved = await install('second');
    await assert.rejects(deferred.stop(), /变化/);
    const pid = (await desktop.client.call('runtime.status')).pid;
    await approved.stop();
    desktop = await openInteractiveRuntime('desktop');
    assert.notEqual((await desktop.client.call('runtime.status')).pid, pid);
    const report = await desktop.client.call('growth.list');
    assert.equal(report.restart, false);
    assert.equal(report.packages.find(item => item.id === 'later').live, true);
  } finally {
    await observer?.close();
    await desktop?.close();
    for (const key of Object.keys(env)) if (saved[key] === undefined) delete process.env[key]; else process.env[key] = saved[key];
  }
});

test('isolation, trust, modified materials and unsafe archive paths are checked before execution', async t => {
  const { root, call, plugin, open, install } = fixture(t);
  await open();
  const native = plugin('startup', { isolation: 'local' });
  await assert.rejects(install(native), /授权/);
  const info = await call('inspect', { path: native });
  writeFileSync(join(native, 'index.mjs'), 'throw Error("never execute")');
  await assert.rejects(call('install', { path: native, evidence: info.evidence, trust: true }), /摘要/);
  const file = join(root, 'invalid.growth');
  writeFileSync(file, JSON.stringify({ schema: 'mokrew.growth/1', files: [['../escape', '']] }));
  await assert.rejects(call('inspect', { path: file }), /路径/);
  // Junctions exercise the same traversal guard without Windows Developer Mode.
  if (process.platform === 'win32') symlinkSync(join(root, 'data'), join(native, 'link'), 'junction');
  else symlinkSync(file, join(native, 'link'));
  await assert.rejects(call('inspect', { path: native }), /链接/);
  await assert.rejects(install(plugin('unsafe', { needs: [{trait:{ id:'mokrew.skills', version:1, interaction:'call', operations:['skills'] }}] })), /需要/);
  await assert.rejects(install(plugin('unsafe.env', { environment: [{ trait: { id: 'sand.file', version: 1, interaction: 'call', operations: ['readFileSync'] } }] })), /受限/);
  const lock = (await call('list')).packages.find(p => p.id === 'mokrew.root');
  await assert.rejects(call('disable', lock), /引导组件/);
});

test('trusted startup and dynamic clients use the same recursive UI loader and the user lock survives restarts', async t => {
  const { open, call, plugin, install, root } = fixture(t);
  let host = await open();
  const path = plugin('draw', { activation: ['startup'], isolation: 'local' });
  const installed = await install(path, { trust: true });
  assert.ok(!installed.live && installed.selected);
  await assert.rejects(call('invoke', { growth: 'draw', action: 'hello' }), /不可用/);
  host = await open();
  assert.equal(await call('invoke', { growth: 'draw', action: 'hello', input: 'active' }), 'active');
  const capability = { id: 'mokrew.web.module', version: 1, interaction: 'call', operations: ['script'], key: 'gallery' };
  const entry = './dist/ui/index.js';
  const source = plugin('gallery', { isolation: 'local', activation: ['dynamic'], entry: './dist/index.js',
    children: [{ name: 'ui', when: 'browser', expose: [capability], declaration: {
      id: 'gallery.ui', entry, version: '1.0.0', provides: [capability], needs: [], environment: [], dependencies: [], optionalDependencies: [],
      browser: { clientOnly: true, entries: ['dist/ui/index.js'], assets: [] },
    }}], views: ['gallery', 'report'], viewDefinitions: [
      { id: 'gallery', operation: 'hello', label: 'Gallery', module: 'gallery', surface: 'sidebar', placement: 'navigation' },
      { id: 'report', operation: 'hello', label: 'Report', module: 'gallery', surface: 'message' },
    ] });
  mkdirSync(join(source, 'dist/ui'));
  const code = 'export function mount(host) { host.textContent = "Gallery" }';
  writeFileSync(join(source, entry), code);
  const manifestPath = join(source, 'growth.json');
  const manifest = JSON.parse(readFileSync(manifestPath, 'utf8'));
  const [side, card] = manifest.viewDefinitions;
  for (const views of [
    [side, { ...card, placement: 'navigation' }],
    [side, { ...card, extensions: ['.stats'] }],
    [side, card, { ...card, id: 'duplicate' }],
    [side, { ...card, id: side.id }],
  ]) {
    writeFileSync(manifestPath, JSON.stringify({ ...manifest, views: views.map(view => view.id), viewDefinitions: views }));
    await assert.rejects(call('inspect', { path: source }), /视图/);
  }
  writeFileSync(manifestPath, JSON.stringify(manifest));
  const client = await install(source, { trust: true });
  const views = host.runtime.snapshot().extensions.entries.find(item => item.id === 'gallery').views;
  assert.deepEqual(views.map(view => [view.id, view.surface, view.placement]), [
    ['gallery', 'sidebar', 'navigation'], ['report', 'message', undefined],
  ]);
  const session = await host.runtime.dispatch('session.new', {});
  const plan = await host.runtime.tools.prepare('gallery_hello', { value: 12 },
    { session, turnId: 'turn', callId: 'card', signal: AbortSignal.timeout(5000) });
  const receipt = await plan.execute();
  assert.deepEqual(receipt.summary.growthView, { id: 'gallery', view: 'report', evidence: client.evidence });
  assert.deepEqual(receipt.value, { value: 12 });
  await assert.rejects(call('invoke', { growth: 'gallery', action: 'gallery', evidence: 'stale' }), /版本/);
  const response = () => fetch(new URL('/_ui/gallery/index.js', host.address.url), { headers: { authorization: 'Bearer ' + host.token } });
  assert.equal(await (await response()).text(), code);
  assert.ok((await call('list')).packages.find(p => p.id === 'gallery').bonds.some(b => b.provider === 'gallery/ui'));
  await call('disable', client);
  assert.equal((await response()).status, 404);
  const lock = JSON.parse(readFileSync(join(root, 'data/data/growths/growth-lock.json')));
  assert.equal(lock.selected.draw, installed.evidence);
  assert.equal(lock.trial, false);
});

test('Peer Bond only invokes explicitly shared read-only operations of the exact Growth artifact', async t => {
  const { open, plugin, install, call, root } = fixture(t);
  const offer = await open();
  const source = plugin('weather', { peerExports: ['hello'] });
  const pack = await install(source);
  const [item] = (await call('list')).peerExports;
  const use = await Host.open(join(root, 'second'));
  try {
    const invitation = await offer.runtime.dispatch('peer.invite', { tree: use.runtime.tree.seed.tree, capabilities: [item.capability] });
    const { peers } = await use.runtime.dispatch('peer.connect', { ...invitation, url: offer.address.url });
    const query = () => use.runtime.dispatch('peer.call', { id: peers[0].id, action: item.capability, input: { place: '南京' } });
    assert.deepEqual(await query(), { place: '南京' });
    await call('disable', pack);
    await assert.rejects(query());
  } finally { await use.close() }
});

test('a process can request a scoped Environment Bond without gaining ambient filesystem access', async t => {
  const { open, call, plugin, install } = fixture(t);
  const host = await open();
  const path = plugin('notes', {
    environment: [{ trait: { id: 'sand.file', interaction: 'call', version: 1, operations: ['readFileSync', 'atomicWrite'] } }],
    permissions: { read: ['$storage'], write: ['$storage'] },
  }, 'export function start(wiring) { const fs = wiring.use(wiring.declaration.environment[0].trait); return { async hello({path}) { await fs.atomicWrite({ path, text:"saved" }); return fs.readFileSync({path}) } } }');
  await assert.rejects(install(path), /授权/);
  const pack = await install(path, { grant: true });
  const use = path => call('invoke', { growth: 'notes', action: 'hello', input: { path } });
  assert.equal(await use('test.txt'), 'saved');
  await assert.rejects(use('../escaped.txt'), /范围/);
  assert.ok(host.runtime.tree.seed.facts().some(b => b.consumer === 'notes' && b.trait === 'sand.file' && b.scope === 'environment'));
  await call('disable', pack);
  assert.ok(host.runtime.tree.seed.facts().filter(b => b.consumer === 'notes').every(b => b.revoked));
});

test('an unsuccessful startup selection falls back to the previously confirmed package', async t => {
  const { open, call, plugin, install } = fixture(t);
  await open();
  const pack = await install(plugin('optional.clock', { activation: ['startup'] }));
  await open();
  const bad = plugin('optional.clock', { version: '2.0.0', activation: ['startup'] }, 'export function start() { throw Error("broken clock") }');
  await install(bad, { replace: pack.evidence });
  await open();
  assert.equal(await call('invoke', { growth: pack.id, action: 'hello', input: 42 }), 42);
  assert.ok((await call('list')).errors.some(error => error.includes('broken clock')));
});

test('development sources are rescanned and a changed pending package cannot displace the confirmed version', async t => {
  const { open, plugin, install, call } = fixture(t);
  await open();
  const stable = await install(plugin('forecast', { isolation: undefined }));
  assert.equal(stable.isolation, 'process');
  const path = plugin('forecast', { activation: ['startup'], version: '2.0.0' });
  const update = await install(path, { development: true, replace: stable.evidence });
  writeFileSync(join(path, 'index.mjs'), 'export function start(){return { hello: () => 8 }}');
  const { candidates } = await call('scan');
  assert.ok(candidates.some(c => c.id === stable.id && c.evidence !== update.evidence && c.source === 'development'));
  await open();
  const result = await call('list');
  assert.equal(result.restart, false);
  assert.ok(result.errors.some(line => line.includes('forecast')));
  assert.ok(result.packages.find(p => p.evidence === stable.evidence)?.selected);
  assert.equal(await call('invoke', { growth: stable.id, action: 'hello', input: 23 }), 23);
});

test('the bundled XLSX provider can be disabled and restored without removing other installed editors or guides', async t => {
  const { open, call } = fixture(t);
  let host = await open();
  const xlsx = (await call('list')).packages.find(p => p.id === 'mokrew.document.xlsx');
  assert.ok(xlsx && xlsx.source === 'builtin' && !xlsx.locked);
  assert.ok((await call('disable', xlsx)).restart);
  host = await open();
  const documentSkill = async () => (await host.runtime.dispatch('skill.show', { id: 'document' })).body;
  assert.doesNotMatch(await documentSkill(), /xlsx\/guide\.md/u);
  assert.match(await documentSkill(), /docx\/guide\.md/u);
  const html = await (await fetch(host.address.url)).text();
  assert.doesNotMatch(html, /"xlsx":\[/u);
  assert.match(html, /"docx":\[/u);
  assert.ok((await call('enable', xlsx)).restart);
  host = await open();
  assert.match(await documentSkill(), /xlsx\/guide\.md/u);
  assert.match(await (await fetch(host.address.url)).text(), /"xlsx":\[/u);
});

test('an independently installed protocol joins the model catalog and routes only its own requests', async t => {
  const { open, plugin, install, call } = fixture(t);
  const host = await open();
  const path = plugin('acme.provider', { isolation: 'local', activation: ['startup', 'dynamic'],
    actions: [], tools: [], toolDefinitions: [],
    provides: [{ id: 'mokrew.model.adapter', version: 1, key: 'acme-chat', interaction: 'mixed',
      operations: ['catalog', 'normalizeUrl', 'catalogModels', 'resolveModel', 'requestBudget', 'request'] }],
  }, `export function start() {
    const model = { id: 'fixture', label: 'Fixture', thinking: { adjustable: false } };
    return {
      catalog: () => ({ protocols: [{id:'acme-chat',name:'Acme Chat',requestPath:'/chat'}], presets:[
        {id:'acme-local',name:'Acme',protocol:'acme-chat',group:'local',url:'http://localhost:3456',models:[model]}] }),
      catalogModels: () => [model], normalizeUrl: value => new URL(value).href, resolveModel: () => model,
      requestBudget: () => ({inputBudget:128, outputBudget:128}),
      request: async provider => ({text:provider.protocol === 'acme-chat' ? 'OK' : ''}),
    };
  }`);
  const adapter = await install(path, { trust: true });
  assert.equal(adapter.live, true);
  const catalog = () => host.runtime.dispatch('provider.catalog');
  assert.ok((await catalog()).protocols.some(item => item.id === 'openai-chat'));
  assert.ok((await catalog()).presets.some(item => item.id === 'acme-local'));
  const response = await host.runtime.dispatch('provider.check', { presetId: 'acme-local', key: '', modelId: 'fixture' });
  assert.equal(response.modelId, 'fixture');
  assert.equal((await call('disable', adapter)).restart, false);
  assert.ok(!(await catalog()).protocols.some(item => item.id === 'acme-chat'));
});

test('HTTPS sources use the supplied network environment and recheck the approved digest on installation', async t => {
  const { root, plugin } = fixture(t);
  const { GrowthCatalogue, inspectPackage } = await import('../dist/tree/node_modules/@mokrew/growth/dist/catalogue.js');
  const source = plugin('remote.calendar');
  const catalogue = new GrowthCatalogue(join(root, 'growths'), [], [], writeFileSync);
  const location = 'https://example.test/remote.growth';
  const { signal } = new AbortController();
  let requests = 0;
  const request = async (url, options) => {
    assert.equal(url, location);
    assert.equal(options.redirect, 'error');
    assert.equal(options.credentials, 'omit');
    requests++;
    const pack = inspectPackage(source);
    const files = [...pack.files.keys()].map(file => [file, readFileSync(join(source, file)).toString('base64')]);
    return new Response(JSON.stringify({ schema: 'mokrew.growth/1', digest: pack.evidence, files }));
  };
  await assert.rejects(catalogue.inspect(location + '?token=secret', false, signal, request), /凭据/);
  const approved = await catalogue.inspect(location, false, signal, request);
  assert.equal(catalogue.packages.size, 0);
  const grant = { digest: approved.evidence, trust: false, grant: false };
  writeFileSync(join(source, 'README.md'), 'New version');
  await assert.rejects(catalogue.inspect(location, false, signal, request, grant), /摘要/);
  rmSync(join(source, 'README.md'));
  const installed = await catalogue.inspect(location, false, signal, request, grant);
  assert.equal(installed.source, 'remote');
  assert.equal(installed.evidence, approved.evidence);
  assert.equal(requests, 3);
});

test('Growth rejects unsupported surfaces and never accepts a message without a trusted UI module', async t => {
  const { plugin, open, call } = fixture(t);
  await open();
  for (const [id, surface] of [['unknown', 'native'], ['inline', 'message'], ['malformed', 0]]) {
    const path = plugin(id, { views: ['main'], viewDefinitions: [{ id: 'main', operation: 'hello', label: id, surface }] });
    await assert.rejects(call('inspect', { path }), /视图/);
  }
});
