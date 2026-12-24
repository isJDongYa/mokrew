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
import { randomUUID } from 'node:crypto';
import { appendFileSync, cpSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { unzipSync } from 'fflate';
import { growthBoundary } from '../scripts/growth-boundaries.mjs';
import { stageEndpoint } from '../dist/tree/node_modules/@mokrew/bond/dist/index.js';
import { Tree } from '../dist/tree/node_modules/@mokrew/growth/dist/index.js';
import { definition } from '../dist/tree/node_modules/@mokrew/growth/dist/module.js';
import { componentEntries } from '../dist/tree/node_modules/@mokrew/growth/dist/manifest.js';
import { Seed } from '../dist/tree/node_modules/@mokrew/seed/dist/index.js';
import { Soil } from '../dist/tree/node_modules/@mokrew/soil/dist/index.js';
import { composition, digest, receiptIssuer, trait, traitValue } from '../dist/tree/node_modules/@mokrew/trait/dist/index.js';
import { installation } from '../dist/tree/node_modules/@mokrew/tree/dist/installation.js';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { operationAt, operationsFor } from '../dist/tree/node_modules/@mokrew/contracts/dist/operations.js';

test('runtime endpoints verify every method and dynamic actions stay within the bound facade', () => {
  const contract = trait('example.counter', 'call', 'read', 'add');
  const owner = { count: 1 };
  const methods = operationsFor(owner, {
    read: state => state.count,
    add: (state, args) => state.count += args.amount,
  });
  assert.equal(traitValue(methods, contract), methods);
  assert.throws(() => traitValue({ read() {} }, contract), /example.counter/);
  assert.throws(() => traitValue({ read() {}, add: 0 }, contract), /example.counter/);
  assert.equal(operationAt(methods, 'add')({ amount: 2 }), 3);
  assert.equal(operationAt(methods, 'read')(), 3);
  assert.equal(operationAt(methods, 'constructor'), undefined);
  assert.equal(operationAt({ invalid: true }, 'invalid'), undefined);
});

test('trait digests order nested object fields and preserve the order of array elements', () => {
  const a = { values: [1, null, { y: 2, x: 1 }], enabled: false };
  const b = { enabled: false, values: [1, null, { x: 1, y: 2 }] };
  assert.equal(digest(a), digest(b));
  assert.notEqual(digest(a), digest({ ...b, values: b.values.toReversed() }));
});

const decl = (id, extra = {}) => ({ id, version: '1.0.0', entry: './dist/index.js',
  needs: [], environment: [], provides: [], dependencies: [], optionalDependencies: [], ...extra });
const privateRead = trait('example.colour', 'call', 'read');
const change = trait('example.colour', 'call', 'read', 'write');
const preview = decl('shared.preview', { entry: './dist/preview/index.js', provides: [change] });
const compose = (id, children) => decl(id, { children });
const slot = (name, declaration, expose = []) => ({ name, declaration, expose });
function setup(t, sands = []) {
  const issuer = receiptIssuer();
  const seed = new Seed(randomUUID(), 'fixture', issuer);
  const soil = new Soil(sands);
  const tree = new Tree({ seed, issuer, soil });
  t.after(() => tree.close());
  return { tree, seed, issuer, soil };
}
const blank = () => ({});
const group = (declaration, start, create) => ({
  declaration, start, child: (part, name) => group(part, wiring => create(part.id, wiring, name), create),
});

test('composition checks direct names, cycles and exact expansion budgets before activation', t => {
  const { tree } = setup(t);
  const panel = compose('example.panel', [slot('preview', preview)]);
  const parent = compose('example.parent', [slot('ui', panel)]);
  assert.equal(composition(parent, { depth: 2, count: 3 }).length, 3);
  assert.equal(composition(parent, { depth: 3, count: 4 }).length, 3);
  assert.throws(() => composition(parent, { depth: 1, count: 3 }), /预算/);
  assert.throws(() => composition(parent, { depth: 2, count: 2 }), /预算/);
  assert.throws(() => tree.register(group(compose('example.parent', [slot('ui', panel), slot('ui', panel)]), blank, blank)), /重复/);
  const cyclic = compose('example.cycle', []);
  cyclic.children.push(slot('loop', cyclic));
  assert.throws(() => tree.register(group(cyclic, blank, blank)), /组成形成循环/);
  assert.throws(() => composition(compose('example.parent', [slot('ui', panel, [change])])), /超出实际能力/);
  assert.deepEqual(tree.declarations(), []);
  assert.deepEqual(tree.instances(), []);
  const recursive = tree.register(group(decl('example.parent', { dependencies: ['./ui'],
    children: [slot('ui', decl('example.panel', { dependencies: ['example.parent'] }))] }), blank, blank));
  assert.throws(() => tree.start(recursive), /依赖形成循环/);
});

test('two private instances of one artifact keep separate state, ownership and permits', t => {
  const { tree, seed } = setup(t);
  const owner = (id, initial) => {
    const source = decl(id, { evidence: 'same-artifact', children: [slot('ui', preview)],
      needs: [{ trait: change, provider: './ui' }] });
    return tree.start(tree.register(group(source, wiring => wiring.use(change, './ui'), () => {
      let value = initial;
      return { read: () => value, write: next => { value = next } };
    })));
  };
  const red = owner('format.one', 'red');
  const blue = owner('format.two', 'blue');
  red.write('scarlet');
  assert.equal(blue.read(), 'blue');
  assert.equal(red.read(), 'scarlet');
  const [a, b] = seed.facts().map(fact => fact.expression.provider);
  assert.equal(a.definition, b.definition);
  assert.equal(a.evidence, b.evidence);
  assert.notEqual(a.instance, b.instance);
  assert.equal(a.parent, 'format.one');
  assert.equal(b.parent, 'format.two');
  assert.equal(tree.instances().length, 2);
  assert.ok(tree.declarations().every(item => !item.children));
  seed.revoke(a);
  assert.throws(red.read, /失效|关闭/);
  assert.equal(blue.read(), 'blue');
  assert.equal(seed.facts().filter(f => !f.revoked).length, 1);
});

test('nested exports attenuate operations at each boundary, including named selection and imports', t => {
  const { tree, seed } = setup(t);
  const nested = compose('example.panel', [slot('tile', preview, [change])]);
  const installed = compose('format.one', [slot('ui', nested, [privateRead]), slot('secret', preview)]);
  const launches = [];
  tree.register(group(installed, blank, (_id, _w, name) => {
    launches.push(name);
    return { read: () => 'public', write: () => assert.fail() };
  }));
  const privateId = 'format.one/secret';
  const exported = 'format.one/ui/tile';
  const user = tree.start(tree.register({
    declaration: decl('other.user', { needs: [{ trait: privateRead }],
      imports: [{ namespace: 'example.', isolation: 'local' }] }), start: w => w,
  }));
  const endpoint = user.use(privateRead);
  assert.equal(endpoint.read(), 'public');
  assert.deepEqual(Object.keys(endpoint), ['read']);
  const editor = tree.start(tree.register({ declaration: decl('other.editor', {
    needs: [{ trait: change, optional: true }] }), start: w => w }));
  assert.equal(editor.optional(change), undefined);
  assert.throws(() => user.import(privateRead, privateId), /缺少 Trait/);
  assert.throws(() => user.import(change, exported), /缺少 Trait/);
  assert.throws(() => user.load(privateId), /未声明/);
  assert.throws(() => tree.startById(privateId), /找不到/);
  assert.throws(() => tree.register({ declaration: decl('other.dependent', { dependencies: [privateId] }), start: blank }), /依赖声明/);
  assert.equal(seed.facts()[0].provider, exported);
  assert.deepEqual(seed.facts()[0].selection.candidates, [exported]);
  assert.deepEqual(launches, ['tile']);
});

test('Seed independently denies a receipt for an unexposed provider and rejects reusing a stale instance', t => {
  const { seed, issuer } = setup(t);
  const owner = compose('format.host', [slot('hidden', preview)]);
  seed.register(owner);
  const slotInfo = composition(owner)[1];
  const need = { trait: privateRead };
  const consumer = seed.enroll(decl('example.external', { needs: [need] }), 'growth');
  const provider = seed.enroll(slotInfo.declaration, 'growth', slotInfo.position);
  const requirement = { consumer, need };
  const expression = { provider, trait: change };
  const receipt = issuer.issue(requirement, expression);
  const selection = { id: randomUUID(), provider: provider.id, candidates: [provider.id], receipt: receipt.id, reason: 'sole-candidate' };
  const forge = () => stageEndpoint(seed, { read: blank }, requirement, expression, receipt, selection, 'intra-tree');
  assert.throws(forge, /组成开放范围/);
  seed.forget(provider);
  assert.throws(() => seed.enroll(decl('forged.id'), 'growth', slotInfo.position), /组成位置不符/);
  const next = seed.enroll(slotInfo.declaration, 'growth', slotInfo.position);
  assert.notEqual(next.instance, provider.instance);
  assert.throws(forge, /未授权组件/);
  assert.equal(seed.facts().length, 0);
});

test('module children do not inherit their owner’s storage, management, or unlisted materials', t => {
  const { tree } = setup(t);
  const child = { ...preview, resources: ['assets/one.bin'] };
  const parent = decl('example.owner', { children: [slot('preview', child)], needs: [{ trait: privateRead }] });
  let received;
  const implementation = definition({ declaration: parent, load: entry => entry === parent.entry
    ? { start: wiring => wiring.use(privateRead) }
    : { start: (_wiring, context) => { received = context; return { read: () => context.readResource('assets/one.bin')[0] } } },
  readResource: () => Uint8Array.of(24) }, { version: '1', store: {}, tree });
  assert.equal(tree.start(tree.register(implementation)).read(), 24);
  assert.deepEqual(Object.keys(received).sort(), ['readResource', 'version']);
  assert.throws(() => received.readResource('assets/two.bin'), /未授权/);
});

test('compiled module boundaries allow private helpers and reject imports and re-exports across slots', () => {
  const check = growthBoundary(resolve('fixture'), compose('example.owner', [slot('preview', preview)]));
  const root = resolve('fixture/dist/index.js');
  const child = resolve('fixture/dist/preview/index.js');
  check(child, "import './colour.js'; export * from './helpers.js';");
  check(root, "import './private/view.js'");
  for (const code of ["export { read } from './preview/index.js'", "import './preview/index.js'",
    "await import('./preview/index.js')", "require('./preview/index.js')", 'import(name)']) {
    assert.throws(() => check(root, code), /跨 Growth|动态导入/);
  }
  assert.throws(() => check(child, "export * from '../private/view.js'"), /跨 Growth/);
  const native = growthBoundary(resolve('fixture'), compose('example.owner', [slot('preview', preview)]), { 'external-addon': '1' });
  const loader = "import {createRequire} from 'node:module'; ";
  native(root, loader + "createRequire(import.meta.url)('external-addon')");
  for (const code of ["createRequire(import.meta.url)('./preview/index.js')", "createRequire(import.meta.url)(value)",
    "createRequire(import.meta.url)('other-addon')", "createRequire(import.meta.url)('@mokrew/growth.example')",
    "createRequire(url)('external-addon')", 'const load = createRequire(import.meta.url)', 'use(createRequire)']) {
    assert.throws(() => native(root, loader + code), /外部依赖/);
  }
  assert.throws(() => native(root, "import {createRequire as load} from 'node:module'"), /装载方式/);
  assert.throws(() => native(child, loader + "createRequire(import.meta.url)('external-addon')"), /装载方式/);
});

test('the installed DOCX child loads on the first image request only, serving exactly the locked PNG', async t => {
  const release = installation();
  const format = release.components.find(item => item.declaration.id === 'mokrew.document.docx');
  const child = format.plan.find(item => item.name === 'borders');
  const archive = child.declaration.resources[0];
  const png = 'whiteFlowers_topRight.png';
  const bytes = unzipSync(format.readResource(archive))[png];
  assert.ok(bytes.length > 0);
  assert.throws(() => format.entry('./dist/format.js'), /未登记/);
  assert.throws(() => format.readResource('growth.json'), /未登记/);
  const locked = [...format.plan.map(slot => slot.declaration.entry.slice(2)), archive];
  for (const file of locked) assert.throws(() => componentEntries(format.declaration, 'growth', locked.filter(item => item !== file)), /未锁定/);
  const home = mkdtempSync(join(tmpdir(), 'mokrew-composition-'));
  t.after(() => rmSync(home, { recursive: true, force: true }));
  const host = await Host.open(home);
  try {
    const { tree } = host.runtime;
    const records = () => tree.seed.facts().filter(item => item.provider === child.position);
    assert.equal(records().length, 0);
    const url = host.address.url;
    for (const file of ['growth.web/dist/index.js', 'document/dist/native.js', 'contracts/dist/tool.js',
      'growth.documents/dist/tools/contracts.js', 'growth.document.docx/dist/borders/index.js']) {
      assert.notEqual((await fetch(url + '/_pkg/' + file)).status, 200, file);
    }
    for (const file of ['growth.web/dist/ui/web.js', 'workbench/dist/ui/elements', 'contracts/dist/entries']) {
      assert.equal((await fetch(url + '/_pkg/' + file)).status, 200, file);
    }
    assert.notEqual((await fetch(url + '/unknown-images/' + png)).status, 200);
    assert.equal(records().length, 0);
    const response = await fetch(url + '/office-art-borders/' + png);
    assert.equal(response.status, 200);
    assert.equal(response.headers.get('content-type'), 'image/png');
    assert.deepEqual(new Uint8Array(await response.arrayBuffer()), bytes);
    assert.notEqual((await fetch(url + '/office-art-borders/invalid.png')).status, 200);
    assert.equal(records().length, 1);
    const [fact] = records();
    assert.equal(fact.consumer, 'mokrew.server');
    assert.equal(fact.expression.provider.parent, 'mokrew.document.docx');
    assert.equal(fact.authority.provider, fact.expression.provider.instance);
    assert.deepEqual(fact.authority.operations, ['image']);
    assert.equal(fact.expression.provider.evidence, format.declaration.evidence);
    assert.ok(!tree.instances().some(item => item.id === child.position));
    assert.throws(() => tree.startById(child.position), /找不到/);
    assert.ok(!tree.declarations().some(item => item.children));
    assert.equal(tree.seed.identity().root.id, release.root.declaration.id);
    console.info('Tree', release.evidence, child.position, fact.authority.provider, bytes.length, 'PNG bytes');
  } finally { await host.close() }
});

test('simultaneous replacement validates temporary endpoints, preserves the live provider and reclaims the loser', async t => {
  const env = trait('example.environment', 'call', 'read');
  const closed = [];
  const { tree, seed, soil } = setup(t, [{
    declaration: decl('example.sand', { provides: [env] }), open: () => ({ read: () => 'env' }), close: () => closed.push('sand'),
  }]);
  const gate = Promise.withResolvers();
  const live = 'example.live';
  const contender = 'example.loser';
  const winner = 'example.winner';
  tree.register({ declaration: decl(live, { provides: [privateRead] }), start: () => ({ read: () => live }) });
  const need = { trait: privateRead };
  let trial;
  const changes = [];
  const client = tree.start(tree.register({
    declaration: decl('example.client', { needs: [need] }), start: wiring => ({ read: () => wiring.use(privateRead).read() }),
    providerReplaced(owner, _contract, previous, current) {
      changes.push([owner.read(), previous.read(), current.read()]);
    },
    async validateProvider(_current, _contract, temporary) {
      if (temporary.read() === contender) {
        trial = temporary;
        await gate.promise;
      }
      return () => {};
    },
  }));
  for (const name of [winner, contender]) tree.register({
    declaration: decl(name, { provides: [privateRead], environment: name === contender ? [{ trait: env }] : [] }),
    start: () => ({ read: () => name }), release: () => closed.push(name),
  });
  const pending = tree.replace('example.client', privateRead, contender);
  assert.equal(trial.read(), contender);
  await assert.rejects(tree.replace('example.client', privateRead, contender), /相同的候选/);
  assert.deepEqual(changes, []);
  assert.equal(client.read(), live);
  const pendingRecord = seed.facts().find(item => item.provider === contender);
  assert.equal(pendingRecord.state, 'committed');
  await tree.replace('example.client', privateRead, winner);
  gate.resolve();
  await assert.rejects(pending, /已改变/);
  assert.throws(() => trial.read(), /已失效/);
  assert.equal(client.read(), winner);
  assert.deepEqual(changes, [[winner, live, winner]]);
  assert.equal(seed.lookup(pendingRecord.transaction).revoked, true);
  assert.deepEqual(closed, [contender, 'sand']);
  assert.equal(soil.checkpoint().size, 0);
  assert.deepEqual(seed.facts().filter(item => !item.revoked).map(item => item.provider), [winner]);
});

test('failed optional child startup only rolls back that attempt, and a retry has fresh authority', async t => {
  const epochs = [];
  const metric = trait('example.metric', 'call', 'read');
  const { tree, seed } = setup(t);
  const shared = tree.register({ declaration: decl('example.metrics', { provides: [metric] }),
    start: () => ({ read: () => 123 }) });
  const reader = tree.start(tree.register({ declaration: decl('example.reader', { needs: [{ trait: metric }] }),
    start: wiring => wiring.use(metric) }));
  const owner = tree.register({
    declaration: decl('example.owner', { needs: [{ trait: privateRead, optional: true, provider: './tile' }],
      children: [slot('tile', { ...preview, needs: [{ trait: metric }] })] }),
    start: wiring => ({ open: () => wiring.optional(privateRead, './tile') }),
    child: declaration => ({
      declaration, start: wiring => ({ read: wiring.use(metric).read }),
      healthy: () => {
        epochs.push(seed.facts().findLast(f => f.consumer === 'example.owner/tile').authority.consumer);
        return epochs.length > 1;
      },
    }),
  });
  const display = tree.start(owner);
  assert.throws(() => display.open(), /健康检查失败/);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(reader.read(), 123);
  assert.equal(display.open().read(), 123);
  assert.notEqual(epochs[0], epochs[1]);
  assert.equal(seed.facts().filter(f => f.provider === shared.declaration.id && !f.revoked).length, 2);
  assert.ok(seed.facts().find(f => f.authority.consumer === epochs[0]).revoked);
});

test('deferred public callers keep shared instances alive and a loaded dependency is an actual hold', async t => {
  const { tree } = setup(t);
  const released = [];
  const old = 'example.before';
  const next = 'example.after';
  tree.register({ declaration: decl(old, { provides: [privateRead] }), start: () => ({ read: () => 'old' }),
    release: () => released.push(old) });
  const reader = id => tree.start(tree.register({ declaration: decl(id, { needs: [{ trait: privateRead }] }),
    start: w => ({ read: () => w.use(privateRead).read() }) }));
  const one = reader('example.one');
  const two = reader('example.two');
  const holder = tree.start(tree.register({ declaration: decl('example.hold', { optionalDependencies: [old] }),
    start: w => w }));
  assert.equal(holder.load(old), true);
  tree.register({ declaration: decl(next, { provides: [privateRead] }), start: () => ({ read: () => 'new' }) });
  await tree.replace('example.one', privateRead, next);
  assert.deepEqual([one.read(), two.read()], ['new', 'old']);
  await tree.replace('example.two', privateRead, next);
  assert.equal(two.read(), 'new');
  assert.deepEqual(released, []);
  await tree.close();
  assert.deepEqual(released, [old]);
});

test('a lazy entry, image archive, browser chunk and stylesheet cannot be swapped after initial verification', t => {
  const base = mkdtempSync(join(tmpdir(), 'mokrew-locked-install-'));
  t.after(() => rmSync(base, { recursive: true, force: true }));
  cpSync(resolve('dist/tree'), base, { recursive: true });
  const installed = installation(base);
  const format = installed.components.find(item => item.declaration.id === 'mokrew.document.docx');
  const slot = format.plan.find(item => item.name === 'borders');
  const file = slot.declaration.resources[0];
  const prefix = 'node_modules/' + format.package + '/';
  for (const [relative, use] of [
    [prefix + slot.declaration.entry.slice(2), () => format.entry(slot.declaration.entry)],
    [prefix + file, () => format.readResource(file)],
    [prefix + 'dist/ui/word-reading-order.js', () => format.readScript('./dist/ui/index.js', 'word-reading-order.js')],
    ['node_modules/@mokrew/growth.document.pptx/dist/ui/slide-qr-engine.js',
      () => installed.components.find(part => part.declaration.id === 'mokrew.document.pptx')
        .readScript('./dist/ui/index.js', 'slide-qr-engine.js')],
    ...['dist/ui/web.js', 'assets/panels.css'].map(file => {
      const path = 'node_modules/@mokrew/growth.web/' + file;
      return [path, () => installed.browserMaterial(path)];
    }),
  ]) {
    const path = join(base, relative);
    const bytes = readFileSync(path);
    assert.ok(use());
    appendFileSync(path, 'changed');
    assert.throws(use, /材料摘要不符/);
    assert.throws(() => installation(base), /材料摘要不符/);
    writeFileSync(path, bytes);
    assert.ok(use());
  }
  assert.equal(installed.browserMaterial(prefix + file), undefined);
});

test('concurrent initialization belongs to one mounted instance; cancellation and retry belong to each caller', async t => {
  const { tree } = setup(t);
  const started = Promise.withResolvers();
  const ready = Promise.withResolvers();
  const attempts = [];
  const clients = ['example.one', 'example.two'].map(id => tree.start(tree.register({
    declaration: decl(id),
    start: wiring => ({
      load: wiring.shared(async signal => {
        const serial = attempts.push({ id, signal });
        if (serial === 1) { started.resolve(); await ready.promise }
        if (serial === 2) throw new Error('cannot prepare second device');
        return { id, serial };
      }),
    }),
  })));
  const cancel = new AbortController();
  const first = clients[0].load(cancel.signal);
  const next = clients[0].load();
  await started.promise;
  cancel.abort(new Error('window closed'));
  await assert.rejects(first, /window closed/);
  assert.equal(attempts.length, 1);
  assert.equal(attempts[0].signal.aborted, false);
  const failing = await Promise.allSettled([clients[1].load(), clients[1].load()]);
  assert.ok(failing.every(a => a.status === 'rejected' && a.reason.message === 'cannot prepare second device'));
  const second = await clients[1].load();
  assert.equal(second.serial, 3);
  ready.resolve();
  const result = await next;
  assert.equal(result, await clients[0].load());
  assert.notEqual(result, second);
  assert.equal(attempts.length, 3);
  await tree.close();
  assert.ok(attempts.every(a => a.signal.aborted));
  await assert.rejects(clients[0].load(), /退出/);
});

test('provider removal waits for accepted work; the new binding accepts requests during that drain', async t => {
  const { tree } = setup(t);
  const unblock = Promise.withResolvers();
  const closing = Promise.withResolvers();
  const retired = [];
  tree.register({
    declaration: decl('example.busy', { provides: [privateRead] }),
    start: wiring => {
      const enter = wiring.shared(async lifetime => {
        lifetime.addEventListener('abort', () => closing.resolve(), { once: true });
        return true;
      });
      return { read: async () => { await enter(); return wiring.hold(() => unblock.promise) } };
    },
    release: () => retired.push('busy'),
  });
  const reader = tree.start(tree.register({
    declaration: decl('example.reader', { needs: [{ trait: privateRead }] }),
    start: wiring => ({ read: () => wiring.use(privateRead).read() }),
  }));
  tree.register({ declaration: decl('example.idle', { provides: [privateRead] }),
    start: () => ({ read: () => 'fresh' }) });
  const read = reader.read();
  await new Promise(resolve => setImmediate(resolve));
  const change = tree.replace('example.reader', privateRead, 'example.idle');
  await closing.promise;
  assert.equal(reader.read(), 'fresh');
  assert.deepEqual(retired, []);
  unblock.resolve('printed');
  assert.equal(await read, 'printed');
  await change;
  assert.deepEqual(retired, ['busy']);
});

test('two environment callers can share a real canvas preparation but keep separate permissions', async t => {
  const { open } = await import('../dist/tree/node_modules/@mokrew/sand.canvas/dist/index.js');
  const canvas = trait('sand.canvas', 'call', 'context');
  const counts = { opened: 0, closed: 0 };
  const { tree, seed } = setup(t, [{
    declaration: decl('example.canvas', { provides: [canvas] }),
    open(wiring) { counts.opened++; return open(wiring) },
    close() { counts.closed++ },
  }]);
  const [window, print] = ['example.window', 'example.print'].map(id => tree.start(tree.register({
    declaration: decl(id, { environment: [{ trait: canvas }] }),
    start: wiring => wiring.use(canvas),
  })));
  const stop = new AbortController();
  const first = window.context(stop.signal);
  const actual = print.context();
  stop.abort(new Error('cancel one view'));
  await assert.rejects(first, /cancel one view/);
  const measure = async () => (await print.context()).createCanvas(1, 1).getContext('2d').measureText('九月 417').width;
  const width = await measure();
  assert.ok(width > 0);
  assert.equal(await actual, await window.context());
  const record = seed.facts().find(f => f.consumer === 'example.window');
  seed.retire(record.transaction);
  assert.throws(() => window.context(), /失效/);
  assert.equal(await measure(), width);
  assert.deepEqual(counts, { opened: 1, closed: 0 });
  await tree.close();
  assert.deepEqual(counts, { opened: 1, closed: 1 });
  console.info('shared canvas', width, 'px', counts);
});

test('format UI is served only through a selected client module without running it or opening a document on the host', async t => {
  const release = installation();
  const home = mkdtempSync(join(tmpdir(), 'mokrew-ui-'));
  t.after(() => rmSync(home, { recursive: true, force: true }));
  const host = await Host.open(home);
  try {
    const { tree } = host.runtime;
    const get = path => fetch(host.address.url + path);
    const receipts = () => tree.seed.facts().filter(item => item.provider?.endsWith('/ui'));
    assert.equal(receipts().length, 0);
    assert.notEqual((await get('/_ui/document-absent/index.js')).status, 200);
    assert.notEqual((await get('/vendor/pdf/build/pdf.mjs')).status, 200);
    for (const format of ['docx', 'xlsx', 'pptx', 'pdf']) {
      const id = 'mokrew.document.' + format;
      const part = release.components.find(item => item.declaration.id === id);
      const slot = part.plan.find(item => item.name === 'ui');
      const { entry } = slot.declaration;
      assert.throws(() => part.entry(entry), /客户端脚本/);
      assert.throws(() => tree.startById(slot.position));
      assert.equal(part.readScript(entry, '../index.js'), undefined);
      assert.equal(part.readScript(entry, 'index.js.map'), undefined);
      assert.equal(release.browserMaterial('node_modules/' + part.package + '/dist/ui/index.js'), undefined);
      assert.notEqual((await get('/_pkg/growth.document.' + format + '/dist/ui/index.js')).status, 200);
      assert.ok(!receipts().some(receipt => receipt.provider === slot.position));
      const base = '/_ui/document-' + format + '/';
      const privateFiles = {
        pdf: ['office-pdf.js', 'pdf-reader.js', 'pdf-embedded-font.js', 'pdf-ocr-panel.js'],
        docx: ['office-word.js', 'word/render/word-pages.js', 'word-reading-order.js', 'word-paper-selection-band.js', 'word-advanced-find.js', 'word/word-paragraph-update.js'],
        xlsx: ['office-sheet.js', 'sheet-view.js', 'sheet-presence.js', 'sheet-picture-processing.js', 'sheet-picture-tools.js', 'worksheet-selection.js', 'sheet-solver.js'],
        pptx: ['office-slides.js', 'slide-canvas-controls.js', 'slide-qr-engine.js', 'slide-chinese-engine.js', 'slide-review.js', 'slide-show-navigation.js'],
      };
      for (const script of ['index.js', ...privateFiles[format]]) {
        assert.notEqual((await get('/_pkg/growth.web/dist/ui/' + script)).status, 200);
        assert.notEqual((await get('/_pkg/growth.document.' + format + '/dist/ui/' + script)).status, 200);
        const response = await get(base + script);
        assert.equal(response.status, 200);
        assert.match(response.headers.get('content-type'), /^text\/javascript/);
        assert.deepEqual(new Uint8Array(await response.arrayBuffer()), new Uint8Array(part.readScript(entry, script)));
      }
      assert.notEqual((await get(base + 'not-published.js')).status, 200);
      const owner = receipts().filter(item => item.provider === slot.position);
      assert.equal(owner.length, 1);
      assert.equal(owner[0].consumer, 'mokrew.server');
      assert.deepEqual(owner[0].authority.operations, ['script']);
      assert.ok(!tree.instances().some(item => item.id === id), 'loading a user interface must not open the server engine');
    }
  } finally { await host.close() }
});


test('browser children reject server dependencies, missing client material and execution in the host', () => {
  const owner = installation().components.find(item => item.declaration.id === 'mokrew.document.docx');
  const files = [...owner.plan.flatMap(({ declaration }) => [declaration.entry.slice(2), ...declaration.resources ?? []])];
  const valid = owner.declaration;
  const changed = mutate => {
    const source = structuredClone(valid);
    const child = source.children.find(item => item.name === 'ui');
    mutate(child, child.declaration);
    return componentEntries(source, 'growth', files);
  };
  assert.doesNotThrow(() => componentEntries(valid, 'growth', files));
  assert.throws(() => changed(child => { delete child.when }), /浏览器交付/);
  assert.throws(() => changed((_, ui) => { ui.needs = [{ trait: privateRead }] }), /客户端模块/);
  assert.throws(() => changed((_, ui) => { ui.resources = ['assets/private.bin'] }), /客户端模块/);
  assert.throws(() => changed((_, ui) => { ui.provides[0].operations.push('save') }), /客户端模块/);
  assert.throws(() => changed((_, ui) => { ui.browser.entries = ['dist/index.js'] }), /客户端模块/);
  assert.throws(() => componentEntries(valid, 'growth', files.filter(name => name !== 'dist/ui/index.js')), /未锁定/);
  let hostLoads = 0;
  const module = definition({ declaration: valid, load() { hostLoads++; throw new Error('unexpected host evaluation') } },
    { version: valid.version });
  assert.throws(() => module.child(valid.children.find(child => child.name === 'ui').declaration).start({}), /浏览器脚本未安装/);
  assert.equal(hostLoads, 0);
});
