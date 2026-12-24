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
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, renameSync, rmSync, statSync, symlinkSync, utimesSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { parentDirectory } from '../dist/tree/node_modules/@mokrew/contracts/dist/file-observation.js';
import { FileChanges } from '../dist/tree/node_modules/@mokrew/growth.files/dist/file-changes.js';
import { workspaceSearch } from '../dist/tree/node_modules/@mokrew/growth.files/dist/workspace-search.js';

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

test('an active search recovers missed nested renames, without polling an unobserved or private tree', t => {
  t.mock.timers.enable({ apis: ['Date', 'setInterval', 'setTimeout'] });
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-search-watch-')));
  const data = join(root, 'profile');
  const skills = join(data, 'skills');
  const templates = join(data, 'templates');
  const folders = Array.from({ length: 40 }, (_, i) => join(root, 'folder-' + String(i).padStart(2, '0')));
  for (const path of [skills, templates, ...folders]) mkdirSync(path, { recursive: true });
  const nested = join(folders.at(-1), 'nested');
  mkdirSync(nested);
  folders.push(nested);
  const extra = join(nested, 'live.md');
  const probes = [];
  const files = new FileChanges({
    realpathSync,
    statSync(path, options) {
      if (!options?.bigint) probes.push(path);
      return statSync(path, options);
    },
    watch() { return { on() {}, close() {} }; },
  }, data, skills, templates);
  t.after(() => { files.close(); rmSync(root, { recursive: true, force: true }); });
  const client = randomUUID();
  const revision = () => files.snapshot(client).paths['tree:' + root];
  const tick = () => {
    probes.length = 0;
    t.mock.timers.tick(4000);
    t.mock.timers.tick(65);
    assert.ok(probes.length <= 32);
    assert.ok(probes.every(path => folders.includes(path)));
  };
  const search = () => {
    const tracking = files.trackSearch(root);
    const report = workspaceSearch({ realpathSync, statSync, readdirSync, readFileSync },
      data, root, 'needle', {}, 20, new AbortController().signal, tracking.visit);
    tracking.finish();
    return report.value.paths;
  };
  assert.equal(files.trackSearch(root), undefined);
  assert.equal(files.trackSearch(skills), undefined);
  files.observe(client, [{ kind: 'tree', path: root }]);
  const before = revision();
  assert.deepEqual(search(), []);
  writeFileSync(join(data, 'hidden.txt'), 'needle');
  tick();
  tick();
  assert.equal(revision(), before);
  assert.deepEqual(search(), []);
  writeFileSync(extra, 'needle');
  utimesSync(nested, 10, 10);
  tick();
  assert.equal(revision(), before);
  tick();
  const added = revision();
  assert.ok(added > before);
  tick();
  assert.deepEqual(probes, []);
  assert.equal(revision(), added);
  assert.deepEqual(search(), [extra]);
  rmSync(extra);
  tick();
  tick();
  const removed = revision();
  assert.ok(removed > added);
  assert.deepEqual(search(), []);
  renameSync(nested, join(data, 'old-folder'));
  mkdirSync(nested);
  tick();
  tick();
  assert.ok(revision() > removed);
  assert.deepEqual(search(), []);
  files.observe(client, []);
  tick();
  assert.deepEqual(probes, []);
  assert.equal(files.trackSearch(root), undefined);
});

test('host paths keep their separator and volume when observing a library directory', () => {
  assert.equal(parentDirectory('/tasks/a\\b/SKILL.md'), '/tasks/a\\b');
  assert.equal(parentDirectory('/notes.txt'), '/');
  assert.equal(parentDirectory('C:\\notes.txt'), 'C:\\');
  assert.equal(parentDirectory('C:/notes.txt'), 'C:/');
  assert.equal(parentDirectory('\\\\host\\volume\\test\\PROMPT.md'), '\\\\host\\volume\\test');
});

test('visible library directories reconcile missed changes while unrelated profile paths stay private', t => {
  t.mock.timers.enable({ apis: ['Date', 'setInterval', 'setTimeout'] });
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-library-')));
  const data = join(root, 'profile');
  const skills = join(data, 'skills');
  const templates = join(data, 'templates');
  const skill = join(skills, 'example');
  const prompt = join(templates, 'team', 'guide');
  const unrelated = join(data, 'sessions');
  for (const path of [skill, prompt, unrelated]) mkdirSync(path, { recursive: true });
  const changes = new FileChanges({ realpathSync, statSync, watch: () => ({ on() {}, close() {} }) }, data, skills, templates);
  t.after(() => { changes.close(); rmSync(root, { recursive: true, force: true }); });
  const alias = join(skill, 'other');
  symlinkSync(unrelated, alias, process.platform === 'win32' ? 'junction' : 'dir');
  const client = randomUUID();
  const workspace = changes.observe(client, [
    ...[skill, prompt, unrelated, alias, data].map(path => ({ kind: 'directory', path })),
    ...[root, skills, templates, prompt].map(path => ({ kind: 'tree', path })),
  ]);
  assert.deepEqual(Object.keys(workspace.paths).sort(), ['directory:' + skill, 'directory:' + prompt, 'tree:' + root].sort());
  const tick = () => {
    t.mock.timers.tick(4000);
    t.mock.timers.tick(65);
    const state = changes.snapshot(client);
    assert.equal(state.paths['tree:' + root], workspace.paths['tree:' + root]);
    return state;
  };
  writeFileSync(join(skill, 'outside.md'), 'draft');
  utimesSync(skill, 10, 10);
  const added = tick();
  assert.ok(added.skills > workspace.skills);
  assert.equal(added.templates, workspace.templates);
  rmSync(join(skill, 'outside.md'));
  const removed = tick();
  assert.ok(removed.skills > added.skills);
  writeFileSync(join(prompt, 'PROMPT.fr.md'), 'exemple');
  utimesSync(prompt, 10, 10);
  const localized = tick();
  assert.equal(localized.skills, removed.skills);
  assert.ok(localized.templates > removed.templates);
  changes.observe(client, []);
  utimesSync(skill, 30, 30);
  t.mock.timers.tick(4100);
  assert.equal(changes.snapshot().skills, localized.skills);
});
