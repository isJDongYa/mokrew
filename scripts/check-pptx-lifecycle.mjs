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
import { tree } from './document-check.mjs';
import assert from 'node:assert/strict';
import { chmodSync, closeSync, copyFileSync, mkdirSync, mkdtempSync, openSync, readdirSync, readFileSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { test } from 'node:test';
import { pathToFileURL } from 'node:url';

const fixtures = resolve(process.argv[2] ?? '../../test_echo_code/test1/__echoink_document_fixtures__/pptx');
const artifacts = resolve(process.argv[3] ?? 'dist/test-results/pptx-lifecycle');
const { RunningTree } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')));
const name = 'pptx-36-dispatch-package.pptx';
const originalTitle = 'Dock transfer inspection';
const proposal = 'Dock native draft awaiting review';
const other = 'Dock field review saved concurrently';
const editedAfterConflict = 'Dock retained draft accepted by dispatch';

async function inWorkspace(run) {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-pptx-lifecycle-')));
  const workspace = join(root, 'project');
  mkdirSync(workspace);
  const path = join(workspace, name);
  copyFileSync(join(fixtures, name), path);
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'home');
  const runtime = new RunningTree(join(root, 'state'));
  try {
    const { id: workspaceId } = await runtime.dispatch('workspace.add', { path: workspace, name: 'PPTX draft review' });
    const call = async (action, data, scope = {}) => {
      const args = { workspace: workspaceId, ...scope, ...data };
      if (action === 'document.command' && args.revision === undefined) {
        args.revision = (await runtime.dispatch('document.status', { workspace: workspaceId, ...scope, id: args.id })).revision;
      }
      return runtime.dispatch(action, args);
    };
    const { id } = await call('document.open', { path });
    await call('document.mode', { id, edit: true });
    await run({ call, id, path, workspace, workspaceId, runtime });
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(root, { recursive: true, force: true });
  }
}

const revision = (id, from, to) => ({ id, command: { kind: 'presentation.replaceText', slideId: '256', search: from, replacement: to } });
const title = async (call, id, owner = {}) => (await call('document.preview', { id }, owner)).content.presentation.slides[0].elements
  .find(element => element.id === '2').text;
function evidence(name, bytes) {
  mkdirSync(artifacts, { recursive: true });
  writeFileSync(join(artifacts, name), bytes);
}

test('PPTX-E020/E028/E029 and V127 retain a visible native draft across an operating system write failure and atomically retry', {
  skip: process.platform === 'win32' || process.getuid?.() === 0,
}, () => inWorkspace(async ({ call, id, path, workspace }) => {
  const original = readFileSync(path);
  const oldHandle = openSync(path, 'r');
  const inode = statSync(path).ino;
  const mode = statSync(workspace).mode & 0o777;
  try {
    await call('document.command', revision(id, originalTitle, proposal));
    assert.equal(await title(call, id), proposal);
    assert.deepEqual(readFileSync(path), original);
    try {
      chmodSync(workspace, mode & ~0o222);
      await assert.rejects(call('document.save', { id }), { code: 'EACCES' });
      assert.equal(await title(call, id), proposal);
      assert.equal((await call('document.status', { id })).dirty, true);
      assert.deepEqual(readFileSync(path), original);
      assert.equal(statSync(path).ino, inode);
      assert.equal((await call('document.preview', { id, view: 'pptx-file-versions' })).content.backup, undefined);
    } finally { chmodSync(workspace, mode); }
    await call('document.save', { id });
    assert.notEqual(statSync(path).ino, inode);
    assert.deepEqual(readFileSync(oldHandle), original);
    assert.equal(statSync(path).mode & 0o777, 0o644);
    await call('document.discard', { id });
    const { id: reopened } = await call('document.open', { path });
    assert.equal(await title(call, reopened), proposal);
    evidence('pptx-36-draft-atomic-retry.pptx', readFileSync(path));
  } finally { closeSync(oldHandle); }
}));

test('PPTX-E021/E022/E024 and V128 preserve current edits after a competing session atomically saves', () => inWorkspace(async ({ call, id, path, workspace }) => {
  const original = readFileSync(path);
  const losingBase = await call('document.status', { id });
  const { id: session } = await call('session.new', { name: 'Other dispatch editor' });
  const owner = { session };
  const { id: rival } = await call('document.open', { path }, owner);
  assert.notEqual(rival, id);
  await call('document.mode', { id: rival, edit: true }, owner);
  await call('document.command', revision(rival, originalTitle, other), owner);
  await call('document.command', revision(id, originalTitle, proposal));
  assert.equal(await title(call, id), proposal);
  assert.equal(await title(call, rival, owner), other);
  assert.deepEqual(readFileSync(path), original);
  await call('document.save', { id: rival }, owner);
  const winningBytes = readFileSync(path);
  const versions = (await call('document.preview', { id, view: 'pptx-file-versions' })).content;
  assert.equal(versions.dirty, true);
  assert.equal(versions.conflict, true);
  assert.equal(versions.loadedVersion, losingBase.version);
  assert.notEqual(versions.disk.file.version, versions.loadedVersion);
  await assert.rejects(call('document.save', { id }), { code: 'pptx-save-conflict' });
  assert.equal(await title(call, id), proposal);
  await call('document.command', revision(id, proposal, editedAfterConflict));
  assert.equal(await title(call, id), editedAfterConflict);
  const draftPath = join(workspace, 'dispatch-conflict-draft.pptx');
  await call('document.save', { id, path: draftPath });
  assert.deepEqual(readFileSync(path), winningBytes);
  await call('document.discard', { id });
  const { id: reopened } = await call('document.open', { path: draftPath });
  assert.equal(await title(call, reopened), editedAfterConflict);
  assert.equal(await title(call, rival, owner), other);
  evidence('pptx-36-draft-conflict-copy.pptx', readFileSync(draftPath));
}));

test('PPTX-E027 one typed transaction creates and styles a page and rolls it back if a dependent edit fails', () => inWorkspace(async ({ call, id, path }) => {
  const first = await call('document.preview', { id });
  const slides = first.content.presentation.slides;
  const next = String(Math.max(...slides.map(item => Number(item.id))) + 1);
  const create = { kind: 'presentation.addSlide', position: slides.length, name: 'Dispatch sign-off' };
  const fill = { kind: 'presentation.setSlideBackground', slideId: next, background: { color: '#B9D4E3' } };
  const batch = commands => ({ id, revision: first.document.revision, command: { kind: 'document.batch', commands } });
  await assert.rejects(call('document.command', batch([create, { ...fill, slideId: '123' }])), /slide/iu);
  const afterFailure = await call('document.preview', { id });
  assert.equal(afterFailure.document.revision, first.document.revision);
  assert.equal(afterFailure.document.dirty, false);
  assert.deepEqual(afterFailure.content.presentation.slides.map(item => item.id), slides.map(item => item.id));
  const after = await call('document.command', batch([create, fill]));
  assert.equal(after.revision, first.document.revision + 1);
  assert.equal(after.cursor, first.document.cursor + 1);
  const last = (await call('document.preview', { id })).content.presentation.slides.at(-1);
  assert.equal(last.id, next);
  assert.equal(last.name, create.name);
  assert.equal(last.background.fill.color, fill.background.color);
  await call('document.save', { id });
  await call('document.discard', { id });
  const { id: reopened } = await call('document.open', { path });
  const saved = (await call('document.preview', { id: reopened })).content.presentation.slides.at(-1);
  assert.deepEqual([saved.id, saved.name, saved.background.fill.color], [next, create.name, fill.background.color]);
  evidence('pptx-36-draft-native-transaction.pptx', readFileSync(path));
}));

test('PPTX-C010 acknowledges the persisted revision while subsequent edits remain dirty', () => inWorkspace(async ({ call, id, path, runtime }) => {
  const documents = runtime.tree.startById('mokrew.documents');
  const provider = runtime.tree.startById('mokrew.document.pptx');
  const native = provider.get(id).native;
  const writeFiles = documents.files;
  const base = await call('document.command', revision(id, originalTitle, proposal));
  let editDuringWrite;
  documents.files = {
    ...writeFiles,
    atomicWrite(target, bytes, mode, beforePublish) {
      writeFiles.atomicWrite(target, bytes, mode, beforePublish);
      if (target === path && !editDuringWrite) {
        editDuringWrite = documents.command(id, { ...revision(id, proposal, other), revision: documents.get(id).revision });
      }
    },
  };
  try {
    const saved = await call('document.save', { id });
    assert.ok(editDuringWrite, 'second edit was requested before the save acknowledged its native version');
    await editDuringWrite;
    assert.equal(saved.cleanCursor, base.cursor);
    assert.equal((await call('document.status', { id })).dirty, true);
    assert.equal(native.state().dirty, true, 'later native edit must not be acknowledged as saved');
    assert.equal(await title(call, id), other);
    const firstSave = readFileSync(path);
    const first = (await call('document.open', { path }, { session: (await call('session.new', { name: 'Cold save witness' })).id })).id;
    const firstNative = provider.get(first).native;
    assert.equal(firstNative.ast().presentation.slides[0].elements.find(item => item.id === '2').text, proposal);
    evidence('pptx-36-first-concurrent-save.pptx', firstSave);
    await call('document.save', { id });
    assert.equal(native.state().dirty, false);
    await call('document.discard', { id });
    const { id: reopened } = await call('document.open', { path });
    assert.equal(await title(call, reopened), other);
    evidence('pptx-36-second-concurrent-save.pptx', readFileSync(path));
  } finally {
    documents.files = writeFiles;
  }
}));

test('PPTX-C010 rejects a compiled snapshot superseded before the disk write', () => inWorkspace(async ({ call, id, path, runtime }) => {
  const documents = runtime.tree.startById('mokrew.documents');
  const getEngine = documents.engine;
  const original = readFileSync(path);
  await call('document.command', revision(id, originalTitle, proposal));
  // Keep the registered provider identity intact so the test actually reaches
  // serialization instead of failing the provider replacement guard.
  const native = await getEngine.call(documents, documents.get(id));
  const resolve = documents.formatEngine;
  const active = documents.engines.get(id);
  let injected = false;
  const wrapped = Object.create(native, { serialize: { value: async (...args) => {
    const result = await native.serialize(...args);
    injected = true;
    await call('document.command', revision(id, proposal, other));
    return result;
  } } });
  documents.formatEngine = format => format === 'pptx' ? wrapped : resolve(format);
  documents.engines.set(id, { ...active, provider: wrapped });
  try {
    await assert.rejects(call('document.save', { id }), /当前文档已变更，请重新保存/u);
    assert.equal(injected, true);
  } finally {
    documents.engines.set(id, active);
    documents.formatEngine = resolve;
  }
  assert.deepEqual(readFileSync(path), original);
  assert.equal(await title(call, id), other);
  assert.equal((await call('document.status', { id })).dirty, true);
  await call('document.save', { id });
  const finalized = readFileSync(path);
  assert.notDeepEqual(finalized, original);
  await call('document.discard', { id });
  const { id: reopened } = await call('document.open', { path });
  assert.equal(await title(call, reopened), other);
  evidence('pptx-36-retried-stale-compiled-save.pptx', finalized);
}));

test('PPTX-K-214/K-215 | A racing disk change after staging leaves the external file and live AST intact', () =>
  inWorkspace(async ({ call, id, path, workspace, runtime }) => {
    const documents = runtime.tree.startById('mokrew.documents');
    const files = documents.files;
    const external = readFileSync(join(fixtures, 'pptx-07-tables-and-charts.pptx'));
    const pendingFiles = () => readdirSync(workspace).filter(name => name.endsWith('.tmp'));
    await call('document.command', revision(id, originalTitle, proposal));
    let staged = false;
    documents.files = {
      ...files,
      atomicWrite(target, bytes, mode, verify) {
        return files.atomicWrite(target, bytes, mode, (...args) => {
          if (target === path) {
            staged = pendingFiles().length === 1;
            writeFileSync(path, external);
          }
          verify?.(...args);
        });
      },
    };
    try { await assert.rejects(call('document.save', { id }), { code: 'pptx-save-conflict' }); }
    finally { documents.files = files; }
    assert.ok(staged);
    assert.deepEqual(pendingFiles(), []);
    assert.deepEqual(readFileSync(path), external);
    assert.equal(await title(call, id), proposal);
    assert.equal((await call('document.status', { id })).dirty, true);
    const copy = join(workspace, 'retry.pptx');
    await call('document.save', { id, path: copy });
    await call('document.discard', { id });
    const opened = await call('document.open', { path: copy });
    assert.equal(await title(call, opened.id), proposal);
    assert.deepEqual(readFileSync(path), external);
  }));
