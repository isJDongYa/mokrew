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
// Exercise the installed runtime across restarts using an isolated, synthetic profile.
import assert from 'node:assert/strict';
import { randomUUID, createHash } from 'node:crypto';
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

const installed = resolve(process.env.MOKREW_DOCUMENT_TREE ?? 'dist/tree');
const sample = resolve(process.env.MOKREW_TEST1_DIR, '__echoink_document_fixtures__/docx/arch07-D417-d1983d44.docx');
const digest = file => createHash('sha256').update(readFileSync(file)).digest('hex');
const version = tree => digest(join(tree, 'tree-lock.json'));
const dir = mkdtempSync(join(tmpdir(), 'mokrew-profile-'));
const workspace = join(dir, 'workspace');
const profile = join(dir, 'profile');
const note = join(workspace, 'note.txt');
const document = join(workspace, 'source.docx');
process.env.MOKREW_DEFAULT_WORKSPACE_DIR = workspace;
const load = async (tree, name) =>
  import(pathToFileURL(join(tree, 'node_modules/@mokrew', name + '.js')));
const { RunningTree } = await load(installed, 'tree/dist/startup');
const { Host } = await load(installed, 'tree/dist/transport');
const secret = randomUUID();
const text = 'Read the saved workspace';
const followup = 'Keep the unsent continuation';
const bytes = 'Local profile fixture';
const picture = Buffer.from('attached material');
const call = (app, workspace) => app.dispatch('tool.invoke', { workspace, name: 'file_read', input: { path: note } });
const report = { installed: version(installed), sample: digest(sample), checks: [] };
try {
  mkdirSync(workspace);
  copyFileSync(sample, document);
  writeFileSync(note, bytes);
  const runtime = new RunningTree(profile);
  let credential, receipt, asset, doc, workspaceId, tree, before, permission;
  try {
    await runtime.prepare();
    workspaceId = runtime.snapshot().defaultWorkspaceId;
    tree = runtime.tree.seed.tree;
    credential = runtime.store.vault.put(secret);
    asset = runtime.resources.create('attachment.txt', picture, { workspaceId });
    const save = value => runtime.dispatch('workbench.save', {
      kind: 'composer', slot: 'new:workspace:' + workspaceId, workspace: workspaceId, value: { text: value, references: [{ kind: 'resource', id: asset.id }] },
    });
    const first = await save(text);
    assert.equal(first.value.references[0].id, asset.id);
    await save(followup);
    receipt = await runtime.dispatch('message.send', { text, workspace: workspaceId, references: first.value.references,
      composer: { key: first.key, revision: first.revision } });
    const sent = runtime.store.read().sessions.find(item => item.id === receipt.sessionId);
    assert.equal(sent.turns[0].input.references[0].id, asset.id);
    await runtime.dispatch('draft.edit', { kind: 'message', workspace: workspaceId, slot: 'terminal', body: 'CLI draft' });
    permission = await runtime.dispatch('session.new', { workspace: workspaceId, name: 'Restricted', permissionMode: 'read-only' });
    doc = await runtime.dispatch('document.open', { path: document, workspace: workspaceId });
    before = await call(runtime, workspaceId);
    assert.equal(before.ok, true);
    assert.ok(JSON.stringify(before).includes(bytes));
  } finally { await runtime.close() }
  for (const attempt of ['first restart', 'second restart']) {
    const host = await Host.open(profile);
    try {
      const app = host.runtime;
      const state = app.store.read();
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
      report.checks.push(attempt + ': session, access, reference, credential, composer, CLI draft, file, tool, document AST');
    } finally { await host.close() }
  }
  console.log(JSON.stringify(report, null, 2));
} finally { rmSync(dir, { recursive: true, force: true }) }
