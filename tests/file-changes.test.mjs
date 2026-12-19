import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { mkdirSync, mkdtempSync, realpathSync, rmSync, statSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { FileChanges } from '../dist/tree/node_modules/@mokrew/growth.files/dist/file-changes.js';

// Some filesystems deliver a nested rename only to the direct directory watcher.
test('one direct event updates overlapping tree observers without notifying siblings or exposing protected changes', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-observe-')));
  const nested = join(root, 'docs', 'nested');
  const sibling = join(root, 'docs-old');
  const data = join(root, 'profile');
  const skills = join(data, 'skills');
  const templates = join(data, 'templates');
  for (const path of [nested, sibling, skills, templates]) mkdirSync(path, { recursive: true });
  const handlers = new Map();
  const watch = (folder, { recursive }, notify) => {
    const key = String(recursive) + ':' + folder;
    handlers.set(key, notify);
    return { on() {}, close() { handlers.delete(key); } };
  };
  const files = new FileChanges({ realpathSync, statSync, watch }, data, skills, templates);
  t.after(() => { files.close(); rmSync(root, { recursive: true, force: true }); });
  const tree = randomUUID();
  const direct = randomUUID();
  const file = join(nested, 'file.md');
  const parent = join(root, 'docs');
  const roots = [root, parent, nested, sibling];
  const before = files.observe(tree, roots.map(path => ({ kind: 'tree', path })));
  files.observe(direct, [{ kind: 'file', path: file }]);
  const change = async (recursive, directory, name) => {
    const { promise, resolve, reject } = Promise.withResolvers();
    const timer = setTimeout(() => reject(new Error('change was not delivered')), 3000);
    const stop = files.subscribe(resolve);
    try {
      handlers.get(String(recursive) + ':' + directory)('rename', name);
      await promise;
    } finally { clearTimeout(timer); stop(); }
  };
  await change(false, nested, 'file.md');
  const revision = files.snapshot(direct).paths['file:' + file];
  const observed = files.snapshot(tree);
  for (const folder of [root, parent, nested]) {
    assert.ok(observed.paths['tree:' + folder] > before.paths['tree:' + folder]);
    assert.equal(observed.paths['tree:' + folder], revision);
  }
  assert.equal(observed.paths['tree:' + sibling], before.paths['tree:' + sibling]);
  await change(true, skills, 'SKILL.md');
  const privateChange = files.snapshot(tree);
  assert.ok(privateChange.skills > observed.skills);
  assert.deepEqual(privateChange.paths, observed.paths);
  files.observe(tree, []);
  await change(false, nested, 'file.md');
  assert.ok(files.snapshot(direct).paths['file:' + file] > revision);
  assert.deepEqual(files.snapshot(tree).paths, {});
});
