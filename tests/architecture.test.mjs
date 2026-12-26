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
import { spawn, spawnSync } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { once } from 'node:events';
import { appendFileSync, cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { DatabaseSync } from 'node:sqlite';
import { basename, dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { test } from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { Endpoint, stageEndpoint } from '../dist/tree/node_modules/@mokrew/bond/dist/index.js';
import { documentEngine } from '../dist/tree/node_modules/@mokrew/contracts/dist/document-engine.js';
import { create as createDocx } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/format.js';
import { createBlankDocx } from '../dist/tree/node_modules/@mokrew/growth.document.docx/dist/blank.js';
import { eventReader } from '../dist/tree/node_modules/@mokrew/contracts/dist/entries.js';
import { fixtureTree } from './tree-fixture.mjs';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { Seed } from '../dist/tree/node_modules/@mokrew/seed/dist/index.js';
import { SeedJournal } from '../dist/tree/node_modules/@mokrew/seed/dist/seed-journal.js';
import { Soil } from '../dist/tree/node_modules/@mokrew/soil/dist/index.js';
import { digest, receiptIssuer, trait } from '../dist/tree/node_modules/@mokrew/trait/dist/index.js';
import { connectLocal, Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { Store } from '../dist/tree/node_modules/@mokrew/storage/dist/index.js';
import { defaultWorkspaceDirectory } from '../dist/tree/node_modules/@mokrew/growth.workspaces/dist/default-directory.js';

const documentFixture = () => process.env.MOKREW_TEST_FIXTURES
  ? readFileSync(resolve(process.env.MOKREW_TEST_FIXTURES, 'files', 'sample1.docx'))
  : createBlankDocx();

const defaultWorkspace = mkdtempSync(join(tmpdir(), 'mokrew-architecture-workspace-'));
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = defaultWorkspace;
test.after(() => rmSync(defaultWorkspace, { recursive: true, force: true }));

const declaration = (id, parts = {}) => ({
  id, version: '1.0.0', entry: './fixtures.js', provides: [], needs: [], environment: [],
  dependencies: [], optionalDependencies: [], ...parts,
});
const scratch = t => {
  const dir = mkdtempSync(join(tmpdir(), 'mokrew-architecture-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  return dir;
};
const key = () => randomUUID();

test('default workspace paths follow the platform, including redirected Windows Documents', () => {
  const provision = directory => directory;
  assert.equal(defaultWorkspaceDirectory('darwin', '/Users/sample', provision).path, '/Users/sample/Documents/mokrew');
  assert.equal(defaultWorkspaceDirectory('linux', '/home/sample', provision).path, '/home/sample/mokrew');
  const drive = 'D:\\mokrew';
  assert.equal(defaultWorkspaceDirectory('win32', 'C:\\Users\\sample', provision, () => assert.fail()).path, drive);
  assert.equal(defaultWorkspaceDirectory('win32', 'C:\\Users\\sample', path => path === drive ? undefined : path,
    () => 'C:\\Users\\sample\\OneDrive\\Documents').path, 'C:\\Users\\sample\\OneDrive\\Documents\\mokrew');
});

test('reopening the runtime preserves credentials, attachments and workspace ownership', async t => {
  const destination = join(scratch(t), 'runtime');
  const workspaceId = key();
  const sessionId = key();
  const attachment = { id: key(), name: 'attachment.txt', mime: 'text/plain', file: key() };
  const store = new Store(destination);
  let identity;
  let credential;
  try {
    identity = store.read().treeId;
    credential = store.vault.put('fixture-vault-value');
    mkdirSync(dirname(store.resourceFile(attachment.file)), { recursive: true });
    writeFileSync(store.resourceFile(attachment.file), 'fixture attachment');
    const now = new Date().toISOString();
    store.write(state => {
      state.defaultWorkspace = { id: workspaceId, directory: defaultWorkspace };
      state.workspaces.push({ id: workspaceId, name: basename(defaultWorkspace), path: defaultWorkspace });
      state.sessions.push({ id: sessionId, name: 'Saved session', workspaceId,
        createdAt: now, updatedAt: now, systemPrompt: '', queue: [], turns: [] });
      state.resources.push(attachment);
    });
  } finally { store.close() }

  const runtime = new RunningTree(destination);
  try {
    await runtime.prepare();
    const snapshot = runtime.snapshot();
    assert.equal(snapshot.tree, identity);
    assert.equal(snapshot.defaultWorkspaceId, workspaceId);
    assert.equal(snapshot.workspaces.find(workspace => workspace.id === workspaceId).path, realpathSync.native(defaultWorkspace));
    assert.equal(snapshot.sessions.find(session => session.id === sessionId).workspaceId, workspaceId);
    assert.equal(runtime.store.vault.get(credential), 'fixture-vault-value');
    assert.equal(runtime.resources.bytes(attachment.id).toString(), 'fixture attachment');
  } finally { await runtime.close() }
});

test('workspace databases keep accepted messages and revisioned home drafts separate', async t => {
  const directory = scratch(t);
  const target = scratch(t);
  const host = await Host.open(directory);
  let firstId;
  let otherId;
  let sessionId;
  try {
    firstId = host.runtime.snapshot().defaultWorkspaceId;
    otherId = (await host.runtime.dispatch('workspace.add', { path: target })).id;
    async function save(workspace, text, attachments = []) {
      return host.runtime.dispatch('workbench.save', {
        kind: 'composer', slot: 'new:workspace:' + workspace, workspace, value: { text, attachments },
      });
    }
    const asset = host.runtime.resources.create('fixture.txt', Buffer.from('draft attachment'), { workspaceId: firstId });
    const sent = await save(firstId, 'Workspace one submitted text', [asset.id]);
    const edited = await save(firstId, 'Typing continued during submission', [asset.id]);
    const restored = { kind: 'composer', slot: 'new:workspace:' + firstId, workspace: firstId, composerRevision: sent.revision };
    await assert.rejects(host.runtime.dispatch('workbench.save', { ...restored, value: sent.value }), /其他窗口已修改草稿/u);
    const same = await host.runtime.dispatch('workbench.save', { ...restored, value: edited.value });
    assert.equal(same.revision, edited.revision);
    await save(otherId, 'Independent workspace draft');
    for (const slot of ['first-terminal', 'second-terminal']) {
      await host.runtime.dispatch('draft.edit', { kind: 'message', workspace: firstId, slot, body: slot });
    }
    await assert.rejects(host.runtime.dispatch('message.send', { workspace: firstId, text: '' }), /正文或引用/u);
    const receipt = await host.runtime.dispatch('message.send', {
      workspace: firstId, text: sent.value.text, references: sent.value.references,
      composer: { key: sent.key, revision: sent.revision },
    });
    sessionId = receipt.sessionId;
    const records = await host.runtime.dispatch('workbench.list');
    assert.equal(records.find(entry => entry.workspaceId === firstId).revision, edited.revision);
    assert.equal(records.find(entry => entry.workspaceId === otherId).value.text, 'Independent workspace draft');
  } finally { await host.close() }
  const persisted = new Store(directory);
  try {
    const terminalDrafts = persisted.read().drafts.filter(draft => draft.target === 'workspace:' + firstId);
    assert.deepEqual(terminalDrafts.map(draft => draft.body).sort(), ['first-terminal', 'second-terminal']);
  } finally { persisted.close() }
  const app = new DatabaseSync(join(directory, 'data', 'app.sqlite3'), { readOnly: true });
  try {
    assert.equal(app.prepare("SELECT COUNT(*) AS total FROM records WHERE collection IN ('sessions', 'turns', 'workbench')").get().total, 0);
  } finally { app.close() }
  for (const [id, count, text] of [[firstId, 1, 'Typing continued during submission'], [otherId, 0, 'Independent workspace draft']]) {
    const database = new DatabaseSync(join(directory, 'data', 'workspaces', id, 'sessions.sqlite3'), { readOnly: true });
    try {
      const sessions = database.prepare("SELECT id FROM records WHERE collection = 'sessions'").all();
      assert.equal(sessions.length, count);
      if (count) assert.equal(sessions[0].id, sessionId);
      const draft = database.prepare("SELECT value FROM records WHERE collection = 'workbench'").get();
      assert.equal(JSON.parse(draft.value).value.text, text);
    } finally { database.close() }
  }
});

test('reopening applies committed cross-workspace records and discards uncommitted ones', t => {
  const directory = scratch(t);
  const one = key();
  const two = key();
  const transaction = key();
  const store = new Store(directory);
  try {
    store.write(next => {
      next.workspaces.push({ id: one, name: 'First' }, { id: two, name: 'Second' });
      next.workbench = [];
    });
  } finally { store.close() }
  const record = workspace => ({
    key: JSON.stringify([workspace, '', 'composer', 'new:workspace:' + workspace]),
    workspaceId: workspace, kind: 'composer', slot: 'new:workspace:' + workspace,
    value: { text: 'Prepared draft', references: [] }, revision: 2,
  });
  for (const [workspace, id] of [[one, transaction], [two, key()]]) {
    const db = new DatabaseSync(join(directory, 'data', 'workspaces', workspace, 'sessions.sqlite3'));
    const value = record(workspace);
    try {
      db.prepare('INSERT INTO pending_stage VALUES (?, ?)').run(id, JSON.stringify({
        put: [{ collection: 'workbench', id: value.key, owner: '', position: 0, value: JSON.stringify(value) }],
        remove: [],
      }));
    } finally { db.close() }
  }
  const app = new DatabaseSync(join(directory, 'data', 'app.sqlite3'));
  try {
    app.prepare('INSERT INTO pending_commit VALUES (1, ?)').run(JSON.stringify({ id: transaction, workspaces: [one] }));
  } finally { app.close() }
  for (let i = 0; i < 2; i++) {
    const reopened = new Store(directory);
    try { assert.deepEqual(reopened.read().workbench, [record(one)]) } finally { reopened.close() }
  }
});

test('Root selects compatible Growth and Sand declarations and starts optional providers on first use', async () => {
  const cap = trait('fixture.value', 'call', 'read');
  const env = trait('fixture.environment', 'call', 'read');
  const optional = trait('fixture.optional', 'call', 'read');
  for (const selection of ['first', 'second']) {
    const events = [];
    const environment = new Soil(['first', 'second'].map(name => ({
      declaration: declaration('fixture.sand.' + name, { provides: [env] }),
      open: () => ({ read: () => name }),
      close: () => { events.push('sand-' + name) },
    })), { [env.id]: 'fixture.sand.' + selection });
    const tree = fixtureTree({ id: key(), evidence: 'verified fixture', root: 'fixture.root', soil: environment,
      choices: { [cap.id]: 'fixture.' + selection } });
    const root = tree.register({
      declaration: declaration('fixture.root', { needs: [{ trait: cap, optional: true }, { trait: optional, optional: true }] }),
      start(wiring) {
        for (const name of ['first', 'second']) tree.register({
          declaration: declaration('fixture.' + name, { provides: [cap], environment: [{ trait: env }] }),
          start: w => ({ read: () => name + '/' + w.use(env).read() }),
          release: () => { events.push(name) },
        });
        tree.register({
          declaration: declaration('fixture.optional', { provides: [optional], needs: [{ trait: cap }] }),
          start: w => ({ read: () => w.use(cap).read() }),
          release: () => { events.push('optional') },
        });
        return { read: () => wiring.use(cap).read(), optional: () => wiring.use(optional).read() };
      },
      release: () => { events.push('root') },
    });
    const forbidden = tree.register({ declaration: declaration('fixture.forbidden'), start() { throw new Error('should not start') } });
    assert.throws(() => tree.start(forbidden), /锁定的首个 Growth/);
    const entry = tree.start(root);
    assert.equal(tree.seed.identity().root.id, 'fixture.root');
    assert.deepEqual(tree.instances().map(item => item.id), ['fixture.root']);
    assert.equal(entry.read(), selection + '/' + selection);
    assert.equal(entry.optional(), selection + '/' + selection);
    assert.ok(tree.seed.facts().some(fact => fact.scope === 'environment' && fact.selection.candidates.length === 2
      && fact.selection.reason === 'configured' && fact.provider === 'fixture.sand.' + selection));
    assert.ok(tree.seed.facts().some(fact => fact.scope === 'intra-tree' && fact.state === 'active'
      && fact.consumer === 'fixture.root' && fact.trait === cap.id && fact.provider === 'fixture.' + selection));
    await tree.close();
    assert.deepEqual(events, ['root', 'optional', selection, 'sand-' + selection]);
    assert.ok(tree.seed.facts().every(fact => fact.revoked));
  }
});

test('failed required or ambiguous dependencies release the Growths and Environment Bonds acquired by that attempt', async () => {
  const cap = trait('fixture.value', 'call', 'read');
  const env = trait('fixture.environment', 'call', 'read');
  const order = [];
  const soil = new Soil([{
    declaration: declaration('fixture.sand', { provides: [env] }),
    open: () => ({ read: () => 'ready' }),
    close: () => { order.push('sand') },
  }]);
  const tree = fixtureTree({ id: key(), evidence: 'verified fixture', soil });
  const first = tree.register({
    declaration: declaration('fixture.first', { provides: [cap], environment: [{ trait: env }] }),
    start: w => ({ read: w.use(env).read }),
    release: () => { order.push('provider') },
  });
  const failed = tree.register({
    declaration: declaration('fixture.failed', { needs: [{ trait: cap }], dependencies: [first.declaration.id] }),
    start: w => ({ read: w.use(cap).read }),
    healthy: () => false,
    release: instance => { assert.equal(instance.read(), 'ready'); order.push('failed') },
  });
  assert.throws(() => tree.start(failed), /健康检查失败/);
  for (const [id, dependencies, pattern] of [
    ['fixture.missing', ['fixture.absent'], /缺少必需 Growth/],
    ['fixture.cycle', ['fixture.cycle'], /依赖形成循环/],
  ]) {
    const item = tree.register({ declaration: declaration(id, { dependencies }), start: () => ({}) });
    assert.throws(() => tree.start(item), pattern);
  }
  tree.register({ declaration: declaration('fixture.another', { provides: [cap] }), start: () => ({ read: () => 'other' }) });
  const ambiguous = tree.register({ declaration: declaration('fixture.ambiguous', { needs: [{ trait: cap }] }), start: () => ({}) });
  assert.throws(() => tree.start(ambiguous), /提供方有歧义/);
  await tree.close();
  assert.deepEqual(order, ['failed', 'provider', 'sand']);
  assert.ok(tree.seed.facts().every(fact => fact.revoked));
});

test('rollback keeps Sand acquired by another Growth while a failed Growth is being released', async () => {
  const env = name => trait('fixture.' + name, 'call', 'read');
  const order = [];
  const hold = Promise.withResolvers();
  const soil = new Soil(['first', 'second'].map(name => ({
    declaration: declaration('fixture.sand.' + name, { provides: [env(name)] }),
    open: () => ({ read: () => name }),
    close: () => { order.push(name) },
  })));
  const tree = fixtureTree({ id: key(), evidence: 'verified fixture', soil });
  const first = tree.register({ declaration: declaration('fixture.first', { environment: [{ trait: env('first') }] }),
    start: w => w.use(env('first')), healthy: () => false, release: () => hold.promise });
  const second = tree.register({ declaration: declaration('fixture.second', { environment: [{ trait: env('second') }] }),
    start: w => w.use(env('second')) });
  assert.throws(() => tree.start(first), /健康检查失败/);
  const active = tree.start(second);
  hold.resolve();
  await delay(5);
  assert.deepEqual(order, ['first']);
  assert.equal(active.read(), 'second');
  await tree.close();
  assert.deepEqual(order, ['first', 'second']);
});

test('Seed proves readiness, commits only valid metadata, confines permits, and cancels expired or revoked calls', async () => {
  const issuer = receiptIssuer();
  const records = [];
  let failCommit = false;
  const seed = new Seed('fixture', 'verified', issuer, { load: () => undefined, save(_state, fact) {
    if (fact?.state === 'committed' && failCommit) throw new Error('fixture disk failure');
    if (fact) records.push(fact);
  } });
  const cap = trait('fixture.read', 'mixed', 'read');
  const need = { trait: cap, isolation: 'local' };
  const demand = { consumer: seed.enroll(declaration('fixture.consumer', { needs: [need] }), 'growth'), need };
  const expression = { provider: seed.enroll(declaration('fixture.provider', { provides: [cap] }), 'growth'), trait: cap };
  const receipt = issuer.issue(demand, expression);
  const selection = { id: key(), candidates: ['fixture.provider'], provider: 'fixture.provider', reason: 'sole-candidate', receipt: receipt.id };
  const implementation = { read(signal) {
    if (signal) return new Promise((_done, rejected) => {
      if (signal.aborted) rejected(signal.reason);
      else signal.addEventListener('abort', () => rejected(signal.reason), { once: true });
    });
    return 'fixture private payload';
  } };
  assert.throws(() => new Endpoint({}, demand, expression, 'local'), /端点尚未就绪/);
  const endpoint = new Endpoint(implementation, demand, expression, 'local');
  assert.throws(() => endpoint.value.read(), /Bond 已失效/);
  const proposal = { transaction: key(), scope: 'intra-tree', requirement: demand, expression, receipt, selection, endpoint: endpoint.description };
  assert.throws(() => seed.prepare({ ...proposal, receipt: { ...receipt, proof: '0'.repeat(64) } }), /收据/);
  assert.throws(() => seed.prepare({ ...proposal, requirement: { ...demand, consumer: { ...demand.consumer, instance: key() } } }), /未授权/);
  assert.deepEqual(seed.prepare(proposal), seed.prepare(proposal));
  assert.throws(() => seed.commit(proposal.transaction, { ...endpoint.description, id: key() }), /尚未就绪/);
  const permit = seed.commit(proposal.transaction, endpoint.description);
  assert.equal(seed.lookup(proposal.transaction).state, 'committed');
  assert.equal(seed.commit(proposal.transaction, endpoint.description), permit);
  assert.throws(() => seed.activate({ ...permit }), /许可无效/);
  const foreign = new Endpoint(implementation, demand, expression, 'local');
  assert.throws(() => foreign.activate(seed, permit), /端点不符/);
  assert.equal(endpoint.activate(seed, permit).read(), 'fixture private payload');
  assert.ok(!JSON.stringify(records).includes('fixture private payload'));
  const cancelled = assert.rejects(endpoint.value.read(new AbortController().signal), /Bond 已关闭/);
  seed.retire(proposal.transaction);
  seed.retire(proposal.transaction);
  await cancelled;
  assert.throws(() => endpoint.value.read(), /Bond 已失效/);
  const staged = stageEndpoint(seed, implementation, demand, expression, receipt, selection, 'intra-tree', { lease: 35 });
  await delay(60);
  assert.equal(seed.lookup(staged.record.transaction).state, 'expired');
  assert.throws(() => staged.activate(), /无效|已关闭|已过期/);
  failCommit = true;
  assert.throws(() => stageEndpoint(seed, implementation, demand, expression, receipt, selection, 'intra-tree'), /disk failure/);
  assert.equal(seed.facts().at(-1).state, 'aborted');
  seed.close();
});

test('derived authorizations retain the original provider, operations, isolation and lease', () => {
  const issuer = receiptIssuer();
  const seed = new Seed('fixture', 'verified', issuer);
  const span = trait('fixture.grant', 'call', 'read', 'write');
  const read = trait('fixture.grant', 'call', 'read');
  const other = trait('fixture.grant', 'call', 'write');
  const provider = seed.enroll(declaration('fixture.provider', { provides: [span] }), 'growth');
  const expression = { provider, trait: span };
  const service = { read: () => 'read', write: () => 'write' };
  function offer(id, need) {
    const requirement = { consumer: seed.enroll(declaration('fixture.' + id, { needs: [need] }), 'growth'), need };
    const receipt = issuer.issue(requirement, expression);
    const selection = { id: key(), candidates: [provider.id], provider: provider.id, reason: 'sole-candidate', receipt: receipt.id };
    return { requirement, receipt, selection };
  }
  const parent = offer('parent', { trait: read, delegate: true });
  const guard = new Endpoint(service, parent.requirement, expression, 'local');
  const proposal = { ...parent, expression, scope: 'intra-tree', transaction: key(), endpoint: guard.description, lease: 9000 };
  seed.prepare(proposal);
  const permit = seed.commit(proposal.transaction, guard.description);
  guard.activate(seed, permit);
  const outOfScope = offer('other', { trait: other });
  assert.throws(() => stageEndpoint(seed, service, outOfScope.requirement, expression, outOfScope.receipt, outOfScope.selection,
    'intra-tree', { upstream: permit }), /超出上游授权/);
  const child = offer('child', { trait: read });
  assert.throws(() => stageEndpoint(seed, service, child.requirement, expression, child.receipt, child.selection,
    'intra-tree', { upstream: permit, lease: 12_000 }), /超出上游授权/);
  const link = stageEndpoint(seed, service, child.requirement, expression, child.receipt, child.selection, 'intra-tree', { upstream: permit });
  assert.equal(link.record.authority.expires, permit.authority.expires);
  const endpoint = link.activate();
  assert.equal(endpoint.read(), 'read');
  assert.equal(endpoint.write, undefined);
  seed.retire(proposal.transaction);
  assert.equal(seed.lookup(link.record.transaction).state, 'revoked');
  assert.throws(() => endpoint.read(), /已失效/);
  seed.close();
});

test('the actual CLI rejects invalid material or missing and duplicate Roots before creating instance state', t => {
  const base = scratch(t);
  cpSync(resolve('dist/tree'), base, { recursive: true });
  const lockFile = join(base, 'tree-lock.json');
  const stamp = join(base, 'tree-lock.sha256');
  const manifest = JSON.parse(readFileSync(lockFile, 'utf8'));
  assert.ok(Object.keys(manifest.materials).every(file => !file.includes('mokrew.growth.language.application/')
    && !file.includes('mokrew.trait.software.document-engine/')));
  const data = join(base, 'new-instance');
  const run = () => spawnSync(process.execPath, [join(base, 'cli.js'), 'status', '--json'], {
    encoding: 'utf8', env: { ...process.env, MOKREW_DATA_DIR: data, MOKREW_RUNTIME_URL: '' },
  });
  function check(pattern) {
    const result = run();
    assert.notEqual(result.status, 0);
    assert.match(result.stderr, pattern);
    assert.equal(existsSync(data), false);
  }
  function lock(document) {
    const payload = JSON.stringify(document);
    writeFileSync(lockFile, payload);
    writeFileSync(stamp, createHash('sha256').update(payload).digest('hex'));
  }
  const root = manifest.components.findIndex(part => part.declaration.id === manifest.root);
  lock({ ...manifest, schema: 2 });
  check(/环境或版本/);
  for (const selection of [undefined, { ...manifest.selection, profile: 'headless', browser: false },
    { ...manifest.selection, formats: ['xlsx'] }, { ...manifest.selection, formats: ['xlsx', 'xlsx', 'docx', 'pptx'] }]) {
    lock({ ...manifest, selection });
    check(/安装选择/);
  }
  const missing = structuredClone(manifest);
  missing.root = 'fixture.missing';
  lock(missing);
  check(/唯一的首个 Growth/);
  const duplicate = structuredClone(manifest);
  duplicate.components.push(duplicate.components[root]);
  lock(duplicate);
  check(/唯一的首个 Growth/);
  lock(manifest);
  const rootEntry = join(base, 'node_modules', manifest.components[root].package, manifest.components[root].declaration.entry);
  appendFileSync(rootEntry, '\nthrow new Error("Root executed unexpectedly");\n');
  check(/材料摘要不符.*growth\.root\/dist\/index\.js/);
});

test('a Tree loads a separately versioned DOCX package selected by release materials without changing Root', async t => {
  const area = mkdtempSync(join(resolve('dist'), '.assembly-fixture-'));
  t.after(() => rmSync(area, { recursive: true, force: true }));
  const base = join(area, 'installed');
  cpSync(resolve('dist/tree'), base, { recursive: true });
  const lock = join(base, 'tree-lock.json');
  const json = path => JSON.parse(readFileSync(path, 'utf8'));
  const save = (path, data) => writeFileSync(path, JSON.stringify(data, null, 2) + '\n');
  const manifest = json(lock);
  const packages = join(base, 'node_modules');
  const source = manifest.components.find(part => part.declaration.id === 'mokrew.document.docx');
  const root = manifest.components.find(part => part.declaration.id === manifest.root);
  for (const kind of ['sand', 'soil', 'seed', 'growth']) {
    assert.ok(manifest.components.some(part => part.kind === kind));
  }
  assert.equal(new Set(manifest.components.map(part => part.package)).size, manifest.components.length);
  assert.ok(Object.keys(json(join(packages, root.package, 'package.json')).dependencies)
    .every(name => !name.startsWith('@mokrew/growth.')));
  const alternate = '@mokrew/growth.document.docx-fixture';
  const target = join(packages, alternate);
  cpSync(join(packages, source.package), target, { recursive: true });
  const version = '1.2.3';
  const metadata = { ...json(join(target, 'package.json')), name: alternate, version };
  const declaration = { ...json(join(target, 'growth.json')), id: 'fixture.document.docx', version };
  save(join(target, 'package.json'), metadata);
  save(join(target, 'growth.json'), declaration);
  appendFileSync(join(target, declaration.entry), `
export function healthy(owner) {
  const project = owner.project.bind(owner);
  owner.project = async (...args) => ({ ...await project(...args), fromPackage: '${alternate}' });
  return true;
}
`);
  const paths = manifest.packages[source.package].files;
  const files = paths.map(path => [path, createHash('sha256').update(readFileSync(join(target, path))).digest('hex')]);
  files.sort(([a], [b]) => a.localeCompare(b));
  for (const [path, hash] of files) manifest.materials['node_modules/' + alternate + '/' + path] = hash;
  manifest.packages[alternate] = { version, files: paths, evidence: digest(files) };
  manifest.components.push({ kind: 'growth', package: alternate, declaration });
  manifest.choices.growth['mokrew.document.engine.docx'] = declaration.id;
  const { browserMaterials } = await import('../scripts/browser-materials.mjs');
  manifest.browser = browserMaterials(base, manifest);
  assert.ok(manifest.browser.includes('node_modules/' + alternate + '/dist/ui/index.js'));
  save(lock, manifest);
  writeFileSync(join(base, 'tree-lock.sha256'), createHash('sha256').update(readFileSync(lock)).digest('hex'));

  const workspace = join(area, 'workspace');
  mkdirSync(workspace);
  const path = join(workspace, 'fixture.docx');
  writeFileSync(path, documentFixture());
  const { RunningTree: Installed } = await import(pathToFileURL(join(packages, '@mokrew/tree/dist/startup.js')));
  const app = new Installed(join(area, 'state'));
  try {
    const ws = await app.dispatch('workspace.add', { path: workspace });
    const doc = await app.dispatch('document.open', { path, workspace: ws.id });
    const { content } = await app.dispatch('document.preview', { id: doc.id });
    assert.equal(content.fromPackage, alternate);
    const bound = app.tree.seed.facts().find(item => item.trait === 'mokrew.document.engine.docx' && item.state === 'active');
    assert.equal(bound.provider, declaration.id);
    assert.equal(bound.expression.provider.evidence, manifest.packages[alternate].evidence);
    assert.equal(app.tree.seed.identity().root.evidence, manifest.packages[root.package].evidence);
    assert.ok(!app.tree.instances().some(instance => instance.id === source.declaration.id));
  } finally { await app.close() }
});

test('an abnormal exit retains identity and committed facts, recovers a stale lock and refuses old Boot permits', async t => {
  const home = scratch(t);
  const source = 'import { RunningTree } from "./dist/tree/node_modules/@mokrew/tree/dist/startup.js"; const runtime = new RunningTree(process.argv[1]); '
    + 'await runtime.prepare(); await runtime.dispatch("session.new", { name: "persisted" }); '
    + 'console.log(JSON.stringify(runtime.tree.seed.identity())); setInterval(() => {}, 60000);';
  const child = spawn(process.execPath, ['--input-type=module', '-e', source, home], { stdio: ['ignore', 'pipe', 'inherit'] });
  let prior;
  try {
    const exit = once(child, 'exit');
    const [chunk] = await Promise.race([once(child.stdout, 'data'), exit.then(() => { throw new Error('Fixture exited before readiness') })]);
    prior = JSON.parse(chunk.toString());
    assert.throws(() => new RunningTree(home), /已由运行端/);
  } finally {
    const exited = once(child, 'exit');
    if (child.exitCode === null && child.signalCode === null) { child.kill('SIGKILL'); await exited }
  }
  const old = new SeedJournal(join(home, 'data', 'seed')).load();
  assert.ok(old.records.some(fact => fact.state === 'active' && fact.boot === prior.boot));
  const owner = JSON.parse(readFileSync(join(home, 'run', 'runtime.lock'), 'utf8'));
  writeFileSync(join(home, 'run', '.' + owner.id + '.recover'), JSON.stringify({ id: key(), pid: owner.pid }));
  appendFileSync(join(home, 'data', 'seed', 'seed-journal.jsonl'), '{"transaction":');
  const fresh = new RunningTree(home);
  try {
    const running = await fresh.dispatch('runtime.status');
    assert.equal(running.tree, prior.tree);
    assert.equal(running.installation, prior.installation);
    assert.notEqual(running.instance, prior.instance);
    assert.notEqual(running.boot, prior.boot);
    assert.equal(running.runGeneration, prior.runGeneration + 1);
    assert.equal((await fresh.dispatch('session.list'))[0].name, 'persisted');
    const oldActive = old.records.find(fact => fact.state === 'active');
    assert.equal(fresh.tree.seed.lookup(oldActive.transaction).state, 'revoked');
    assert.throws(() => fresh.tree.seed.commit(oldActive.transaction, oldActive.endpoint), /事务无效/);
  } finally { await fresh.close() }
  assert.equal(existsSync(join(home, 'run', 'runtime.lock')), false);
});

test('local command resources are released after the owning process crashes', async t => {
  const home = scratch(t);
  const data = join(home, 'state');
  const pidFile = join(home, 'fixture.pid');
  const fixture = join(home, 'hold.cjs');
  writeFileSync(fixture, 'require("node:fs").writeFileSync("fixture.pid", String(process.pid)); setTimeout(() => {}, 60000);');
  // CMD stays alive as an intermediate process, so its child must be reaped too.
  const command = process.platform === 'win32'
    ? 'chcp > console.txt && echo 子进程>> console.txt && node hold.cjs'
    : 'exec node hold.cjs';
  const source = `
    import { RunningTree } from './dist/tree/node_modules/@mokrew/tree/dist/startup.js';
    const [area, state, command] = process.argv.slice(1);
    const tree = new RunningTree(state);
    const workspace = await tree.dispatch('workspace.add', { path: area });
    const args = { name: 'terminal_run', workspace: workspace.id, input: { command } };
    process.stdout.write('ready\\n');
    await tree.dispatch('tool.invoke', args);
  `;
  const owner = spawn(process.execPath, ['--input-type=module', '-e', source, home, data, command], {
    stdio: ['ignore', 'pipe', 'inherit'],
  });
  const exited = once(owner, 'exit');
  const waitFor = async (condition, phase, timeout) => {
    const signal = AbortSignal.timeout(timeout);
    while (!condition()) {
      if (signal.aborted) assert.fail('Timed out waiting for ' + phase);
      await delay(50);
    }
  };
  let recovered;
  try {
    await Promise.race([once(owner.stdout, 'data', { signal: AbortSignal.timeout(15_000) }),
      exited.then(() => { throw new Error('Fixture supervisor exited before startup') })]);
    await waitFor(() => existsSync(pidFile) && /^\d+$/u.test(readFileSync(pidFile, 'utf8')),
      'the terminal command to start', process.platform === 'win32' ? 30_000 : 5_000);
    const commandPid = Number(readFileSync(pidFile, 'utf8'));
    process.kill(commandPid, 0);
    if (process.platform === 'win32') {
      assert.match(readFileSync(join(home, 'console.txt'), 'utf8').trimEnd(), /65001\r?\n子进程$/u);
    }
    owner.kill('SIGKILL');
    await exited;
    await waitFor(() => {
      try { process.kill(commandPid, 0); return false }
      catch (error) { if (error.code !== 'ESRCH') throw error; return true }
    }, 'the terminal command to be reaped', 5_000);
    recovered = await Host.open(data);
    assert.deepEqual(await recovered.runtime.dispatch('browser.list'), []);
  } finally {
    if (owner.exitCode === null && owner.signalCode === null) { owner.kill('SIGKILL'); await exited }
    if (recovered) await recovered.close();
    else {
      const state = await Host.open(data).catch(() => undefined);
      await state?.close();
    }
  }
});

test('the same local client rediscovers a restarted runtime after losing its original connection', async t => {
  const home = scratch(t);
  const first = await Host.open(home);
  let client, prior;
  try {
    client = await connectLocal(home, 'tui');
    assert.ok(client);
    assert.equal((await client.call('runtime.snapshot')).tree, first.runtime.store.read().treeId);
    prior = await client.call('runtime.status');
    assert.equal(prior.boot, first.runtime.tree.seed.identity().boot);
  } finally { await first.close() }
  await assert.rejects(client.call('runtime.snapshot'));
  const next = await Host.open(home);
  try {
    // Windows reuses a named pipe derived from the data directory. Unix sockets
    // have a new private directory for each boot.
    if (process.platform === 'win32') assert.equal(first.address.socket, next.address.socket);
    else assert.notEqual(first.address.socket, next.address.socket);
    assert.equal((await client.call('runtime.snapshot')).tree, next.runtime.store.read().treeId);
    const current = await client.call('runtime.status');
    assert.equal(current.boot, next.runtime.tree.seed.identity().boot);
    assert.notEqual(current.boot, prior.boot);
    assert.equal(current.runGeneration, prior.runGeneration + 1);
  } finally { await client.close(); await next.close() }
});

test('workbench event snapshots and scoped bytes use the selected entry with the same identity and sequence', async t => {
  const home = scratch(t);
  const host = await Host.open(home);
  const stop = new AbortController();
  try {
    const headers = { authorization: 'Bearer ' + host.token };
    const bound = (consumer, provider, contract) => host.runtime.tree.seed.facts().some(fact =>
      fact.consumer === consumer && fact.provider === provider && fact.requirement.need.trait.id === contract && fact.state === 'active');
    const assertEntry = name => {
      const surface = 'mokrew.' + name;
      assert.ok(bound('mokrew.server', surface, 'mokrew.surface.entry'), 'Server binds ' + surface);
      assert.ok(bound(surface, 'mokrew.entry', 'mokrew.entry'), surface + ' binds the business entry');
    };
    const dispatch = async (action, args, entry) => {
      const response = await fetch(host.address.url + '/api/action', {
        method: 'POST', headers: { ...headers, 'content-type': 'application/json', ...(entry && { 'x-mokrew-entry': entry }) },
        body: JSON.stringify({ action, args }),
      });
      assert.equal(response.status, 200);
      return (await response.json()).result;
    };
    // The runtime can publish between the snapshot request and the SSE handshake.
    // Observe that interval through a second surface, including background publications.
    const history = new Map();
    const unsubscribe = host.runtime.subscribe('web', cursor => history.set(cursor.sequence, cursor));
    t.after(unsubscribe);
    const before = await dispatch('runtime.snapshot', {});
    history.set(before.cursor.sequence, before.cursor);
    assertEntry('web');
    const received = [];
    const response = await fetch(host.address.url + '/api/events', {
      headers: { ...headers, 'x-mokrew-entry': 'tui' }, signal: AbortSignal.any([stop.signal, AbortSignal.timeout(30_000)]),
    });
    assert.equal(response.status, 200);
    const read = response.body.getReader();
    const parse = eventReader(cursor => received.push(cursor));
    const synchronise = async expected => {
      while (!received.length || received.at(-1).sequence < expected.sequence) {
        const chunk = await read.read();
        assert.equal(chunk.done, false);
        parse(chunk.value);
      }
      assert.deepEqual(received.find(cursor => cursor.sequence === expected.sequence), expected);
      for (const cursor of received) assert.deepEqual(cursor, history.get(cursor.sequence));
    };
    parse((await read.read()).value);
    assert.ok(received[0].sequence >= before.cursor.sequence);
    assert.equal(received[0].boot, before.cursor.boot);
    assert.equal(received[0].tree, before.cursor.tree);
    await synchronise(host.runtime.cursor('web'));
    assertEntry('tui');
    const asset = await dispatch('resource.upload', { name: 'fixture.txt', base64: Buffer.from('scoped asset').toString('base64') }, 'desktop');
    assertEntry('desktop');
    const after = host.runtime.snapshot();
    assert.equal(after.cursor.boot, before.cursor.boot);
    assert.ok(after.cursor.sequence > received.at(-1).sequence);
    await synchronise(after.cursor);
    const resourceUrl = host.address.url + '/api/resource/' + asset.id;
    assert.equal((await fetch(resourceUrl, { headers: { 'x-mokrew-entry': 'cli' } })).status, 401);
    assert.equal(bound('mokrew.server', 'mokrew.cli', 'mokrew.surface.entry'), false);
    assert.equal(bound('mokrew.cli', 'mokrew.entry', 'mokrew.entry'), false);
    const file = await fetch(resourceUrl, { headers: { ...headers, 'x-mokrew-entry': 'cli' } });
    assert.equal(await file.text(), 'scoped asset');
    for (const [range, text, expected] of [['bytes=2-4', 'ope', '2-4'], ['bytes=-5', 'asset', '7-11'], ['bytes=7-', 'asset', '7-11']]) {
      const part = await fetch(resourceUrl, { headers: { ...headers, 'x-mokrew-entry': 'cli', range } });
      assert.equal(part.status, 206);
      assert.equal(part.headers.get('content-range'), 'bytes ' + expected + '/12');
      assert.equal(await part.text(), text);
    }
    assert.equal((await fetch(resourceUrl, { headers: { ...headers, 'x-mokrew-entry': 'cli', range: 'bytes=12-' } })).status, 416);
    assertEntry('cli');
    await read.cancel();
  } finally { stop.abort(); await host.close() }
});

test('real DOCX edits survive an unsuccessful provider replacement and reopen on a compatible provider', async t => {
  const home = scratch(t);
  const runtime = new RunningTree(join(home, 'data'));
  const contract = documentEngine('docx');
  const fixture = join(home, 'fixture.docx');
  writeFileSync(fixture, documentFixture());
  try {
    const activeFormats = () => runtime.tree.instances().filter(item => item.id.startsWith('mokrew.document.'));
    assert.deepEqual(activeFormats(), []);
    const workspace = await runtime.dispatch('workspace.add', { path: home });
    const doc = await runtime.dispatch('document.open', { path: fixture, workspace: workspace.id });
    assert.deepEqual(activeFormats().map(item => item.id), ['mokrew.document.docx']);
    await runtime.dispatch('document.mode', { id: doc.id, edit: true });
    await runtime.dispatch('document.command', { id: doc.id, command: { kind: 'word.insertParagraph', text: 'retained during replacement' } });
    const docGrowth = 'mokrew.documents';
    const bond = () => runtime.tree.seed.facts().findLast(fact => fact.consumer === docGrowth && fact.trait === contract.id && !fact.revoked);
    const prior = bond();
    for (const name of ['failed', 'invalid-state', 'replacement']) runtime.tree.register({
      declaration: declaration('fixture.docx.' + name, { provides: [contract] }),
      start: () => {
        const engine = createDocx();
        if (name === 'invalid-state') engine.open = async () => { throw new Error('fixture document state rejected') };
        return engine;
      },
      healthy: () => name !== 'failed',
      release: owner => owner.release(),
    });
    await assert.rejects(runtime.tree.replace(docGrowth, contract, 'fixture.docx.failed'), /健康检查失败/);
    await assert.rejects(runtime.tree.replace(docGrowth, contract, 'fixture.docx.invalid-state'), /document state rejected/);
    assert.equal(bond().id, prior.id);
    assert.ok(!runtime.tree.instances().some(item => item.id === 'fixture.docx.invalid-state'));
    await runtime.tree.replace(docGrowth, contract, 'fixture.docx.replacement');
    assert.equal(runtime.tree.seed.lookup(prior.transaction).state, 'revoked');
    assert.ok(bond().generation > prior.generation);
    assert.equal(bond().provider, 'fixture.docx.replacement');
    assert.deepEqual(activeFormats(), []);
    const model = await runtime.dispatch('tool.invoke', { name: 'document_read', workspace: workspace.id, input: { id: doc.id } });
    const projected = model.detailResource ? runtime.resources.bytes(model.detailResource).toString('utf8') : JSON.stringify(model);
    assert.match(projected, /retained during replacement/);
    assert.equal((await runtime.dispatch('document.command', { id: doc.id, direction: 'undo' })).dirty, false);
    assert.equal((await runtime.dispatch('document.command', { id: doc.id, direction: 'redo' })).dirty, true);
    await runtime.dispatch('document.save', { id: doc.id });
    await runtime.dispatch('document.discard', { id: doc.id });
    const reopened = await runtime.dispatch('document.open', { path: fixture, workspace: workspace.id });
    const view = await runtime.dispatch('document.preview', { id: reopened.id });
    assert.ok(view.content.word.blocks.some(block => block.text === 'retained during replacement'));
  } finally { await runtime.close() }
});

test('current document state survives restart and an unsupported schema releases the writer', async t => {
  const home = scratch(t);
  const data = join(home, 'state');
  const path = join(home, 'fixture.docx');
  writeFileSync(path, documentFixture());
  const initial = new RunningTree(data);
  let id;
  try {
    const workspace = await initial.dispatch('workspace.add', { path: home });
    id = (await initial.dispatch('document.open', { path, workspace: workspace.id })).id;
    assert.equal(initial.store.read().documents[0].schema, 1);
  } finally { await initial.close() }
  const host = await Host.open(data);
  try {
    assert.equal(host.runtime.store.read().documents[0].schema, 1);
    assert.equal((await host.runtime.dispatch('document.status', { id })).id, id);
    assert.ok(!host.runtime.tree.instances().some(item => item.id === 'mokrew.document.docx'));
    host.runtime.store.write(state => { state.documents[0].schema = 999 });
  } finally { await host.close() }
  await assert.rejects(Host.open(data), /文档状态版本无效/);
  assert.equal(existsSync(join(data, 'run', 'runtime.lock')), false);
  assert.equal(existsSync(join(data, 'run', 'runtime.json')), false);
});

test('Peer activation requires two matching receipts and reconnects with new BootEpochs after either runtime restarts', async t => {
  const home = scratch(t);
  let offer = await Host.open(join(home, 'offer'));
  let use = await Host.open(join(home, 'use'));
  const oldUrl = offer.address.url;
  const active = host => host.runtime.tree.seed.facts().filter(fact => fact.scope === 'peer' && !fact.revoked);
  const identity = offer.runtime.tree.seed.tree;
  try {
    assert.notEqual(identity, use.runtime.tree.seed.tree);
    await assert.rejects(offer.runtime.dispatch('peer.invite', { tree: identity, capabilities: ['status'] }), /独立 Tree/);
    const invitation = await offer.runtime.dispatch('peer.invite', { tree: use.runtime.tree.seed.tree, capabilities: ['status'] });
    const connection = await use.runtime.dispatch('peer.connect', { ...invitation, url: oldUrl });
    const id = connection.peers[0].id;
    const assertPair = () => {
      const outbound = use.runtime.store.read().peers.find(peer => peer.id === id).agreement;
      const inbound = offer.runtime.store.read().peerAgreements.find(peer => peer.terms.id === outbound.terms.id);
      assert.deepEqual(outbound.remote, inbound.local);
      assert.deepEqual(inbound.remote, outbound.local);
      const transcript = digest(outbound.terms);
      assert.equal(outbound.local.body.transcript, transcript);
      for (const side of [offer, use]) {
        const current = active(side);
        assert.equal(current.length, 1);
        assert.equal(current[0].state, 'active');
        assert.equal(current[0].peer.transcript, transcript);
        assert.deepEqual(current[0].authority.operations, ['status']);
      }
      return outbound.terms;
    };
    const opening = assertPair();
    const call = () => use.runtime.dispatch('peer.call', { id, action: 'status' });
    assert.equal((await call()).tree, offer.runtime.tree.seed.tree);
    const previous = [active(offer)[0], active(use)[0]];
    await offer.close();
    assert.deepEqual(active(offer), []);
    await assert.rejects(call());
    offer = await Host.open(join(home, 'offer'), { port: Number(new URL(oldUrl).port) });
    assert.equal(offer.address.url, oldUrl);
    assert.equal((await call()).tree, identity);
    await assert.rejects(use.runtime.dispatch('peer.call', { id, action: 'sessions' }), /未取得有效/);
    for (const [index, host] of [offer, use].entries()) {
      assert.notEqual(active(host)[0].transaction, previous[index].transaction);
      assert.ok(host.runtime.tree.seed.lookup(previous[index].transaction).revoked);
    }
    const rejoined = assertPair();
    assert.equal(opening.id, rejoined.id);
    assert.notEqual(opening.provider.boot, rejoined.provider.boot);
    await use.close();
    use = await Host.open(join(home, 'use'));
    assert.equal((await call()).tree, offer.runtime.tree.seed.tree);
    const restarted = assertPair();
    assert.equal(opening.id, restarted.id);
    assert.notEqual(rejoined.consumer.boot, restarted.consumer.boot);
    await offer.runtime.dispatch('peer.revoke', { id: invitation.id });
    assert.ok(offer.runtime.tree.seed.facts().filter(fact => fact.scope === 'peer').every(fact => fact.revoked));
    await assert.rejects(call(), /403/);
    assert.deepEqual(active(use), []);
    await use.close();
    assert.deepEqual((await offer.runtime.dispatch('peer.list')).invitations, []);
  } finally { await Promise.all([offer.close(), use.close()]) }
});
