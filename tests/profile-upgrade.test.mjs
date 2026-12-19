import { strict as assert } from 'node:assert';
import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, readdirSync, realpathSync, renameSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { Store, storagePaths } from '../dist/tree/node_modules/@mokrew/storage/dist/index.js';

function fixture(t) {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-upgrade-')));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  const original = new Store(root);
  try {
    const id = original.vault.put('kept');
    original.write(state => { state.drafts.push({ kind: 'message', target: 'id', body: 'old draft' }) });
    return { ...storagePaths(root), id, key: original.read().treeId };
  } finally { original.close() }
}

function interrupt(paths) {
  const store = new URL('../dist/tree/node_modules/@mokrew/storage/dist/index.js', import.meta.url);
  const attempt = spawnSync(process.execPath, ['--input-type=module', '-e', `
    import { Store } from ${JSON.stringify(store.href)};
    const working = new Store(process.argv[1], () => {});
    working.write(state => { state.drafts = [] });
    working.vault.remove(process.argv[2]);
    process.exit(71);
  `, paths.root, paths.id], { encoding: 'utf8', timeout: 15_000 });
  assert.equal(attempt.status, 71, attempt.stderr);
  const journal = join(paths.recovery, 'pending.json');
  const name = JSON.parse(readFileSync(journal)).id;
  return { journal, before: join(paths.recovery, name, 'data'), failed: join(paths.recovery, name, 'incomplete') };
}

for (const phase of ['after writing', 'after isolating', 'after restoring']) {
  test('the next owner resumes an interrupted profile rollback ' + phase, t => {
    const paths = fixture(t);
    const { journal, before, failed } = interrupt(paths);
    if (phase !== 'after writing') renameSync(paths.data, failed);
    if (phase === 'after restoring') renameSync(before, paths.data);
    const reopened = new Store(paths.root);
    try {
      assert.equal(existsSync(journal), false);
      assert.equal(reopened.vault.get(paths.id), 'kept');
      assert.equal(reopened.read().treeId, paths.key);
      assert.equal(reopened.read().drafts[0].body, 'old draft');
    } finally { reopened.close() }
  });
}

test('a corrupt backup blocks restart without changing either directory or retaining the lock', t => {
  const paths = fixture(t);
  const { journal, before } = interrupt(paths);
  writeFileSync(join(before, 'app.sqlite3'), 'damaged');
  const original = readFileSync(paths.app);
  assert.throws(() => new Store(paths.root), /副本校验失败/);
  assert.deepEqual(readFileSync(paths.app), original);
  assert.equal(readFileSync(join(before, 'app.sqlite3'), 'utf8'), 'damaged');
  assert.ok(existsSync(journal));
  assert.ok(!existsSync(join(paths.run, 'runtime.lock')));
});

test('a replaced directory cannot be overwritten during recovery', t => {
  const paths = fixture(t);
  const { journal, before } = interrupt(paths);
  renameSync(paths.data, join(paths.root, 'moved'));
  renameSync(paths.run, paths.data);
  assert.throws(() => new Store(paths.root), /已被更换/);
  assert.ok(existsSync(before));
  assert.ok(existsSync(journal));
  assert.ok(!existsSync(paths.app));
});

test('a profile format belongs to durable storage, not to the release or browser selection', t => {
  const paths = fixture(t);
  let commit;
  const live = new Store(paths.root, done => { commit = done });
  try {
    assert.throws(() => new Store(paths.root), /已由运行端/);
    live.write(state => { state.drafts[0].body = 'new draft' });
    commit();
  } finally { live.close() }
  const names = readdirSync(paths.recovery);
  assert.equal(names.length, 1);
  const snapshot = join(paths.recovery, names[0], 'data');
  if (process.platform !== 'win32') {
    assert.equal(statSync(snapshot).mode & 0o077, 0);
    assert.equal(statSync(join(snapshot, 'credentials/master.key')).mode & 0o077, 0);
  }
  const next = new Store(paths.root, () => assert.fail('second migration'));
  try { assert.equal(next.read().drafts[0].body, 'new draft') } finally { next.close() }
  assert.deepEqual(readdirSync(paths.recovery), names);
  writeFileSync(join(paths.data, 'profile-format.json'), '999');
  assert.throws(() => new Store(paths.root), /不受支持/);
  assert.deepEqual(readdirSync(paths.recovery), names);
});

test('backup does not follow a linked file outside the profile', { skip: process.platform === 'win32' }, t => {
  const paths = fixture(t);
  const external = join(paths.root, 'external');
  writeFileSync(external, 'untouched');
  symlinkSync(external, join(paths.data, 'external'));
  const original = readFileSync(paths.app);
  assert.throws(() => new Store(paths.root, () => {}), /特殊文件或链接/);
  assert.deepEqual(readFileSync(paths.app), original);
  assert.equal(readFileSync(external, 'utf8'), 'untouched');
  assert.ok(!existsSync(join(paths.recovery, 'pending.json')));
});
