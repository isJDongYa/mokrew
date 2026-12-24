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
import { spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const base = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const load = (pkg, entry = 'index') => import(pathToFileURL(join(base, 'node_modules/@mokrew', pkg, 'dist', entry + '.js')));
const { Tree } = await load('growth');
const { Seed, SeedJournal } = await load('seed');
const { Soil } = await load('soil');
const { receiptIssuer, trait } = await load('trait');
const { RunningTree } = await load('tree', 'startup');
const read = trait('fixture.reader', 'call', 'read');
const original = 'fixture.original';
const next = 'fixture.new';
const user = 'fixture.client';
const scratch = (t, beforeRemove) => {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-selection-'));
  t.after(async () => {
    try { await beforeRemove?.() }
    finally { rmSync(root, { recursive: true, force: true }) }
  });
  return root;
};

function boot(directory, { stop, assembly = 'installation-A', version = '1.0.0', transient = false } = {}) {
  const journal = new SeedJournal(directory);
  const issuer = receiptIssuer();
  const seed = new Seed('same-tree', assembly, issuer, {
    load: () => journal.load(),
    save(identity, entry, snapshot) {
      journal.save(identity, entry, snapshot);
      // Exit immediately after the durable append. No shutdown hook, caller
      // cleanup or in-memory switch has happened at this point.
      if (stop && entry?.provider === next && entry.state === stop) process.exit(73);
    },
  });
  const tree = new Tree({ seed, issuer, soil: new Soil([]), installed: new Set([user, original, ...(transient ? [] : [next])]),
    choices: { [read.id]: original } });
  const declaration = id => ({ id, version: id === next ? version : '1.0.0', entry: './dist/index.js',
    environment: [], needs: [], provides: [], dependencies: [], optionalDependencies: [] });
  for (const id of [original, next]) {
    tree.register({ declaration: { ...declaration(id), provides: [read] }, start: () => ({ read: () => id }) });
  }
  const client = tree.start(tree.register({
    declaration: { ...declaration(user), needs: [{ trait: read }] },
    start: wiring => ({ endpoint: () => wiring.use(read) }),
  }));
  return { client, tree, seed, journal };
}

if (process.argv[2] === 'interrupt-selection') {
  const { tree } = boot(process.argv[3], { stop: process.argv[4] });
  await tree.replace(user, read, next);
  throw new Error('missed publication boundary');
} else {
  for (const stage of ['committed', 'active']) {
    test('a real exit after ' + stage + ' never restores a permit or a half-validated selection', async t => {
      let runtime;
      const dir = scratch(t, () => runtime?.tree.close());
      const child = spawnSync(process.execPath, [process.argv[1], 'interrupt-selection', dir, stage], {
        encoding: 'utf8', timeout: 30000, env: { ...process.env, NODE_TEST_CONTEXT: '' },
      });
      assert.equal(child.status, 73, child.stderr);
      const last = new SeedJournal(dir).load();
      const candidate = last.records.find(r => r.provider === next);
      assert.equal(candidate.state, stage);
      assert.equal(!!candidate.selectedFor, stage === 'active');
      runtime = boot(dir);
      const { client, seed } = runtime;
      assert.equal(client.endpoint().read(), stage === 'active' ? next : original);
      assert.notEqual(last.boot, seed.incarnation);
      assert.equal(last.installation, seed.installation);
      assert.ok(last.records.every(r => seed.lookup(r.transaction).revoked));
      const active = seed.facts().filter(r => !r.revoked);
      assert.equal(active.length, 1);
      assert.equal(active[0].selection.reason, stage === 'active' ? 'restored' : 'configured');
      assert.notEqual(active[0].authority.consumer, candidate.authority.consumer);
      assert.notEqual(active[0].authority.provider, candidate.authority.provider);
      console.info(stage, 'selected', active[0].provider, active[0].selection.reason, 'generation', active[0].generation);
    });
  }

  test('a transient provider, different installation or replaced artifact cannot inherit a saved choice', async t => {
    for (const options of [{transient:true}, {assembly:'installation-B'}, {version:'1.0.1'}, {}]) {
      const dir = scratch(t);
      const initial = boot(dir, { transient: options.transient });
      await initial.tree.replace(user, read, next);
      const old = initial.client.endpoint();
      assert.equal(old.read(), next);
      await initial.tree.close();
      assert.throws(() => old.read(), /失效/);
      const current = boot(dir, { ...options, transient: false });
      try {
        assert.equal(current.client.endpoint().read(), Object.keys(options).length ? original : next);
        assert.equal(current.seed.facts().filter(r => !r.revoked).length, 1);
      } finally { await current.tree.close() }
    }
  });

  test('process extensions get only tool publication and withdraw their tools, views and queued calls on exit', async t => {
    let app;
    const root = scratch(t, () => app?.close());
    const folder = join(root, 'packages', 'ext.runtime');
    mkdirSync(folder, { recursive: true });
    const id = 'ext.runtime';
    const name = 'ext_runtime_status';
    const entry = './entry.mjs';
    const pkg = { version: '1.0.0', entry };
    writeFileSync(join(folder, 'package.json'), JSON.stringify({ name: id, version: pkg.version, type: 'module', exports: entry }));
    writeFileSync(join(folder, 'growth.json'), JSON.stringify({
      id, ...pkg, isolation: 'process', environment: [], needs: [], dependencies: [], optionalDependencies: [],
      provides: [{ id: 'ext.runtime.service', version: 1, interaction: 'call', operations: ['status'] }],
      views: ['status'], tools: [name], viewDefinitions: [{ id: 'status', label: 'Status', operation: 'status' }],
      toolDefinitions: [{ name: 'status', description: 'Read fixture status', readOnly: true, operation: 'status' }],
    }));
    writeFileSync(join(folder, 'entry.mjs'), 'export function start() { return { status() { return "available" } } }');
    app = new RunningTree(root);
    await app.prepare();
    const { evidence } = await app.dispatch('growth.inspect', { path: folder });
    await app.dispatch('growth.install', { path: folder, evidence, enable: false });
    assert.ok(!app.tools.available().some(item => item.name === name));
    await app.dispatch('growth.enable', { evidence });
    const tools = app.tools;
    const service = app.tree.startById('mokrew.extensions');
    const scopes = app.tree.seed.facts().filter(r => r.consumer === 'mokrew.extensions' && r.trait === 'mokrew.tools');
    assert.deepEqual(scopes.map(r => r.authority.operations), [['publish']]);
    assert.ok(tools.available().some(item => item.name === name));
    assert.equal((await app.dispatch('tool.invoke', { name })).value, 'available');
    const context = { session: { id: 'fixture', turns: [] }, signal: new AbortController().signal };
    const pending = await tools.prepare(name, {}, context);
    await app.close();
    await assert.rejects(pending.execute(), /扩展已退出/);
    await assert.rejects(tools.prepare(name, {}, context), /不可用/);
    assert.deepEqual(service.display().entries, []);
    await assert.rejects(service.invoke({ growth: id, action: 'status' }, new AbortController().signal), /不可用/);
    assert.ok(app.tree.seed.facts().every(r => r.revoked));
  });
}
