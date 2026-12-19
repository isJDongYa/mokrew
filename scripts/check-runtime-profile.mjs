// Run two different builds against synthetic, independently copied profiles.
// Never open a developer's data directory. Keep only non-secret test evidence.
import assert from 'node:assert/strict';
import { randomUUID, createHash } from 'node:crypto';
import { copyFileSync, cpSync, existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { spawnSync } from 'node:child_process';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const previous = resolve(process.argv[2]);
const sameFormat = process.argv[3] === '--same-format';
assert.ok(process.argv.length === 3 || (sameFormat && process.argv.length === 4));
const installed = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const sample = resolve(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__/docx/arch07-D417-d1983d44.docx');
const digest = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const version = tree => digest(join(tree, 'tree-lock.json'));
const inventory = root => readdirSync(root, { recursive: true, withFileTypes: true })
  .filter(entry => entry.isFile())
  .map(entry => join(entry.parentPath, entry.name))
  .sort()
  .map(file => [file.slice(root.length), digest(file)]);
assert.notEqual(version(previous), version(installed));
const dir = mkdtempSync(join(tmpdir(), 'mokrew-previous-'));
const workspace = join(dir, 'workspace');
const backup = join(dir, 'snapshot');
const profile = join(dir, 'candidate');
const incompatible = join(dir, 'unreadable');
const note = join(workspace, 'note.txt');
const document = join(workspace, 'source.docx');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = workspace;
const load = async (tree, name) =>
  import(pathToFileURL(join(tree, 'node_modules/@mokrew', name + '.js')));
const { RunningTree: Previous } = await load(previous, 'tree/dist/startup');
const { Host } = await load(installed, 'tree/dist/transport');
const { Store } = await load(installed, 'storage/dist/index');
const secret = randomUUID();
const text = 'Read the saved workspace';
const followup = 'Keep the unsent continuation';
const bytes = 'Local profile upgrade fixture';
const picture = Buffer.from('attached material');
const call = (app, workspace) => app.dispatch('tool.invoke', { workspace, name: 'file_read', input: { path: note } });
const report = { previous: version(previous), installed: version(installed), sample: digest(sample), checks: [] };
try {
  mkdirSync(workspace);
  copyFileSync(sample, document);
  writeFileSync(note, bytes);
  const prior = new Previous(backup);
  let credential, receipt, asset, doc, workspaceId, tree, before, permission;
  try {
    await prior.prepare();
    workspaceId = prior.snapshot().defaultWorkspaceId;
    tree = prior.tree.seed.tree;
    credential = prior.store.vault.put(secret);
    asset = prior.resources.create('attachment.txt', picture, { workspaceId });
    const save = value => prior.dispatch('workbench.save', {
      kind: 'composer', slot: 'new', workspace: workspaceId, value: { text: value, references: [{ kind: 'resource', id: asset.id }] },
    });
    const first = await save(text);
    assert.equal(first.value.references[0].id, asset.id);
    await save(followup);
    receipt = await prior.dispatch('message.send', { text, workspace: workspaceId, references: first.value.references,
      composer: { key: first.key, revision: first.revision } });
    const sent = prior.store.read().sessions.find(item => item.id === receipt.sessionId);
    assert.equal(sent.turns[0].input.references[0].id, asset.id);
    await prior.dispatch('draft.edit', { kind: 'message', workspace: workspaceId, slot: 'terminal', body: 'CLI draft' });
    permission = await prior.dispatch('session.new', { workspace: workspaceId, name: 'Restricted', permissionMode: 'read-only' });
    doc = await prior.dispatch('document.open', { path: document, workspace: workspaceId });
    before = await call(prior, workspaceId);
    assert.equal(before.ok, true);
    assert.ok(JSON.stringify(before).includes(bytes));
  } finally { await prior.close() }
  const original = inventory(backup);
  assert.ok(original.some(([name]) => name.endsWith('app.sqlite3')));
  assert.ok(original.some(([name]) => name.endsWith('sessions.sqlite3')));
  cpSync(backup, incompatible, { recursive: true });
  const invalid = new Store(incompatible);
  try { invalid.write(state => { state.documents.find(item => item.id === doc.id).schema = 999 }) }
  finally { invalid.close() }
  assert.equal(existsSync(join(backup, 'data/profile-format.json')), sameFormat,
    'Pass --same-format only when verifying a previous release with the current profile format');
  const seed = async () => {
    const { SeedJournal } = await load(installed, 'seed/dist/index');
    return new SeedJournal(join(incompatible, 'data/seed')).load();
  };
  const initialSeed = sameFormat ? await seed() : undefined;
  const oldData = inventory(join(incompatible, 'data'));
  await assert.rejects(Host.open(incompatible), /文档状态版本无效/);
  assert.ok(!existsSync(join(incompatible,'run/runtime.lock')));
  assert.deepEqual(inventory(backup), original);
  if (sameFormat) {
    // Same-format startup issues a fresh Seed generation, even when document recovery rejects a record.
    const current = await seed();
    const userFiles = files => files.filter(([file]) =>
      ![join('/','seed','seed.json'),join('/','seed','seed-journal.jsonl')].includes(file));
    assert.deepEqual(userFiles(inventory(join(incompatible, 'data'))), userFiles(oldData));
    assert.equal(current.installation, initialSeed.installation);
    assert.equal(current.tree, tree);
    assert.equal(current.runGeneration, initialSeed.runGeneration + 1);
    assert.notEqual(current.boot, initialSeed.boot);
    assert.equal(current.evidence, report.installed);
    const revoked = new Set(current.records.filter(r => ['aborted','expired','revoked'].includes(r.state))
      .map(r => r.transaction));
    assert.ok(initialSeed.records.length);
    for (const record of initialSeed.records) assert.ok(revoked.has(record.transaction));
    assert.ok(current.records.every(record => revoked.has(record.transaction)));
    assert.ok(!existsSync(join(incompatible, 'recovery/pending.json')));
    report.rejectedBoot = { prior: initialSeed.runGeneration, next: current.runGeneration,
      oldRecords: initialSeed.records.length, closedRecords: revoked.size, unchanged: userFiles(oldData).length };
    report.checks.push('invalid document refused, every non-Seed file unchanged, no live authority retained');
  } else {
    assert.deepEqual(inventory(join(incompatible, 'data')), oldData);
    assert.ok(!existsSync(join(incompatible, 'recovery/pending.json')));
    report.checks.push('unknown schema rejected before serving, pre-upgrade bytes restored automatically under lock');
    const restored = join(dir, 'restored');
    cpSync(backup, restored, { recursive: true });
    assert.deepEqual(inventory(restored), original);
    // Interrupt a real boot between opening the databases and acknowledging recovery.
    const startup = pathToFileURL(join(installed, 'node_modules/@mokrew/tree/dist/startup.js'));
    const crash = spawnSync(process.execPath, ['--input-type=module', '-e', `
      import { RunningTree } from ${JSON.stringify(startup.href)};
      const candidate = new RunningTree(process.argv[1]);
      candidate.store.write(next => { next.sessions = []; next.drafts = []; next.documents = [] });
      candidate.store.vault.remove(process.argv[2]);
      process.exit(86);
    `, restored, credential], { encoding: 'utf8', timeout: 60_000 });
    assert.equal(crash.status, 86, crash.stderr);
    assert.ok(existsSync(join(restored, 'recovery/pending.json')));
    // Enter the regular boot path and inspect the new snapshot before any more writes.
    const recovered = await Host.open(restored);
    try {
      assert.equal(recovered.runtime.store.vault.get(credential), secret);
      assert.ok(recovered.runtime.store.read().sessions.some(row => row.id === receipt.sessionId));
    } finally { await recovered.close() }
    const snapshots = readdirSync(join(restored, 'recovery')).map(id => join(restored, 'recovery', id, 'data'))
      .filter(path => existsSync(path));
    assert.equal(snapshots.length, 1);
    assert.deepEqual(inventory(snapshots[0]), inventory(join(backup, 'data')));
    report.checks.push('interrupted migration rolled back before retry, automatic backup matches every original file');
    const downgrade = join(dir, 'downgrade');
    mkdirSync(downgrade);
    cpSync(snapshots[0], join(downgrade, 'data'), { recursive: true });
    const recovery = new Previous(downgrade);
    try {
      await recovery.prepare();
      const state = recovery.store.read();
      assert.equal(recovery.tree.seed.tree, tree);
      assert.equal(recovery.store.vault.get(credential), secret);
      assert.deepEqual(Buffer.from(recovery.resources.bytes(asset.id)), picture);
      const turn = state.sessions.find(item => item.id === receipt.sessionId).turns[0];
      assert.equal(turn.input.text, text);
      assert.equal(turn.input.references[0].id, asset.id);
      assert.equal(state.sessions.find(item => item.id === permission.id).permissionMode, 'read-only');
      assert.equal((await recovery.dispatch('workbench.list')).find(item => item.workspaceId === workspaceId).value.text, followup);
      assert.ok(state.drafts.some(item => item.body === 'CLI draft'));
      const result = await call(recovery, workspaceId);
      assert.equal(result.ok, true);
      assert.ok(JSON.stringify(result).includes(bytes));
      assert.equal((await recovery.dispatch('document.status', { id: doc.id })).version, report.sample);
      report.checks.push('previous runtime reopened restored copy, recovered session, credentials, permission, drafts and document');
    } finally { await recovery.close() }
  }
  cpSync(backup, profile, { recursive: true });
  let retained;
  for (const attempt of ['upgrade', 'restart']) {
    const host = await Host.open(profile);
    try {
      const app = host.runtime;
      const state = app.store.read();
      if (sameFormat) {
        const path = join(profile, 'recovery');
        assert.deepEqual(existsSync(path) ? readdirSync(path) : [], []);
      } else {
        const versions = readdirSync(join(profile, 'recovery'));
        assert.equal(versions.length, 1);
        retained ??= versions[0];
        assert.equal(versions[0], retained);
        const snapshot = join(profile, 'recovery', retained, 'data');
        assert.deepEqual(inventory(snapshot), inventory(join(backup, 'data')));
        await assert.rejects(app.dispatch('tool.invoke', { workspace: workspaceId, name: 'file_read',
          input: { path: join(snapshot, 'app.sqlite3') } }), /专用/u);
      }
      assert.equal(JSON.parse(readFileSync(join(profile, 'data/profile-format.json'), 'utf8')), 1);
      assert.equal(app.tree.seed.tree, tree);
      assert.equal(app.store.vault.get(credential), secret);
      assert.ok(!JSON.stringify(app.snapshot()).includes(secret));
      assert.deepEqual(Buffer.from(app.resources.bytes(asset.id)), picture);
      const restricted = state.sessions.find(item => item.id === permission.id);
      assert.equal(restricted.permissionMode, 'read-only');
      const session = state.sessions.find(item => item.id === receipt.sessionId);
      assert.equal(session.workspaceId, workspaceId);
      assert.equal(session.turns[0].input.text, text);
      assert.equal(session.turns[0].input.references[0].id, asset.id);
      const draft = (await app.dispatch('workbench.list')).find(item => item.workspaceId === workspaceId).value;
      assert.equal(draft.text, followup);
      assert.equal(draft.references[0].id, asset.id);
      assert.ok(state.drafts.some(item => item.body === 'CLI draft'));
      const result = await call(app, workspaceId);
      assert.equal(result.ok, true);
      assert.ok(JSON.stringify(result).includes(bytes));
      assert.equal((await app.dispatch('document.status', { id: doc.id })).version, report.sample);
      const projected = await app.dispatch('tool.invoke', { name: 'document_read', workspace: workspaceId, input: {
        id: doc.id, word: { scope: 'paragraph', id: 'word:para:E0000000' },
      } });
      assert.equal(projected.ok, true);
      assert.ok(JSON.stringify(projected.value).includes('ALPHA 417'));
      assert.equal(digest(document), report.sample);
      assert.deepEqual(inventory(backup), original);
      report.checks.push(attempt + ': session, access, reference, credential, composer, CLI draft, file, tool, document AST');
    } finally { await host.close() }
  }
  assert.deepEqual(inventory(backup), original);
  report.checks.push(sameFormat ? 'two boots with unchanged schema and no spurious migration' : 'one retained backup after restart, direct tool access denied');
  report.unchangedFiles = original.length;
  console.log(JSON.stringify(report, null, 2));
} finally { rmSync(dir, { recursive: true, force: true }) }
