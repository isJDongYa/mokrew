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
// Agent side of a native file handoff. Reads are always tied to a single
// session snapshot and writes go through the public edit and save tools.
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { unzipSync } from 'fflate';

export const sha256 = data => createHash('sha256').update(data).digest('hex');
export function changedParts(input, output) {
  const first = unzipSync(input), last = unzipSync(output);
  return [...new Set([...Object.keys(first), ...Object.keys(last)])]
    .filter(name => !name.endsWith('/') && (!first[name] || !last[name] || sha256(first[name]) !== sha256(last[name]))).sort();
}

export async function runHandoff(input, output, { command, inspect, packageCheck, saveAs }) {
  const tree = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
  const { RunningTree } = await import(pathToFileURL(join(tree, 'node_modules/@mokrew/tree/dist/startup.js')));
  const original = readFileSync(input);
  const area = mkdtempSync(join(dirname(output), 'external-agent-'));
  let path = join(area, 'work.pptx');
  writeFileSync(path, original);
  const home = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(area, 'home');
  const engine = new RunningTree(join(area, 'state'));
  const states = [];
  try {
    const { id: workspace } = await engine.dispatch('workspace.add', { path: area });
    const open = async () => (await engine.dispatch('document.open', { workspace, path })).id;
    let id = await open();
    const tool = async (name, args) => {
      let reply = await engine.dispatch('tool.invoke', { workspace, name, input: { id, ...args } });
      if (reply.detailResource) reply = JSON.parse(engine.resources.bytes(reply.detailResource).toString());
      assert.equal(reply.ok, true, reply.text);
      return JSON.parse(reply.text);
    };
    const read = async (label, changed) => {
      let snapshot, revision;
      const state = await inspect(async selector => {
        const item = await tool('document_read', { pptx: { ...selector, ...(snapshot ? { snapshot } : {}) } });
        snapshot ??= item.content.snapshot;
        revision ??= item.document.revision;
        assert.ok(snapshot);
        assert.equal(item.content.snapshot, snapshot);
        assert.equal(item.document.revision, revision);
        return item.content.pptx;
      }, changed);
      states.push({ label, revision, ...state });
      return { snapshot, revision, state };
    };
    const before = await read('before', false);
    let revision = before.revision;
    if (command) {
      await tool('document_edit', { enterEdit: true, revision, command: command(before.state) });
      const live = await read('live', true);
      assert.notEqual(live.snapshot, before.snapshot);
      await engine.dispatch('document.command', { id, direction: 'undo', revision: live.revision });
      const undo = await read('undo', false);
      assert.deepEqual(undo.state, before.state);
      await engine.dispatch('document.command', { id, direction: 'redo', revision: undo.revision });
      const redo = await read('redo', true);
      assert.deepEqual(redo.state, live.state);
      revision = redo.revision;
      assert.deepEqual(readFileSync(path), original);
    }
    if (command || saveAs) {
      const copy = join(area, 'copy.pptx');
      await tool('document_save', { revision, ...(saveAs ? { path: copy } : {}) });
      if (saveAs) {
        assert.deepEqual(readFileSync(path), original);
        path = copy;
      }
    }
    await engine.dispatch('document.discard', { id });
    id = await open();
    const reopened = await read('reopen', Boolean(command));
    assert.equal(reopened.revision, 0);
    const saved = readFileSync(path);
    const result = { ...packageCheck(original, saved, reopened.state), states, saveAs,
      input: sha256(original), output: sha256(saved), tree: readFileSync(join(tree, 'tree-lock.sha256'), 'utf8').trim() };
    assert.deepEqual(readFileSync(input), original);
    writeFileSync(output, saved, { flag: 'wx' });
    writeFileSync(output + '.json', JSON.stringify(result, null, 2) + '\n', { flag: 'wx' });
    console.log('PPTX Agent handoff', result.output);
  } finally {
    await engine.close();
    if (home === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = home;
    rmSync(area, { recursive: true, force: true });
  }
}
