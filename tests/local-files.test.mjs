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
import { execFileSync } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { DatabaseSync } from 'node:sqlite';
import { test } from 'node:test';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';
import { stageLocalLaunchers } from '../scripts/local-launchers.mjs';

const windows = process.platform === 'win32';

test('development launchers separate user workspaces from private runtime data', t => {
  const home = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew dev home-')));
  t.after(() => rmSync(home, { recursive: true, force: true }));
  if (windows) {
    // onboarding.test.mjs exercises the three GUI launchers. Check their development CLI route here.
    const bin = join(home, 'test-app', 'bin');
    mkdirSync(bin, { recursive: true });
    writeFileSync(join(bin, 'mokrew.cmd'), [
      '@echo off',
      'if defined MOKREW_LAUNCH_CLI exit /b 1',
      'if not "%MOKREW_DATA_DIR%"=="%EXPECTED_DATA%" exit /b 2',
      'if not "%MOKREW_DEFAULT_WORKSPACE_DIR%"=="%EXPECTED_WORKSPACE%" exit /b 3',
      'if not "%~1"=="space argument" exit /b 4',
      'echo cli-ok',
    ].join('\r\n'));
    const env = { ...process.env, USERPROFILE: home, MOKREW_LAUNCH_CLI: '1' };
    delete env.MOKREW_DATA_DIR;
    delete env.MOKREW_DEFAULT_WORKSPACE_DIR;
    for (const entry of stageLocalLaunchers(home, 'test-app', 'win32').slice(1)) {
      const launch = overrides => execFileSync(join(process.env.SystemRoot, 'System32', 'cmd.exe'),
        ['/d', '/v:off', '/c', basename(entry), '"space argument"'],
        { cwd: home, env: { ...env, ...overrides }, encoding: 'utf8', windowsVerbatimArguments: true, timeout: 15_000 });
      const data = join(home, '.mokrew-dev');
      assert.equal(launch({ EXPECTED_DATA: data, EXPECTED_WORKSPACE: join(home, 'Documents', 'mokrew-dev') }).trim(), 'cli-ok');
      assert.equal(launch({ MOKREW_DEFAULT_WORKSPACE_DIR: home, EXPECTED_DATA: data, EXPECTED_WORKSPACE: home }).trim(), 'cli-ok');
    }
    return;
  }
  for (const platform of ['darwin', 'linux']) {
    const bundle = join(home, 'test-app');
    const program = join(bundle, platform === 'darwin' ? 'Contents/MacOS' : '', 'mokrew');
    mkdirSync(dirname(program), { recursive: true });
    writeFileSync(program, '#!/bin/sh\nprintf "%s\\n" "$MOKREW_DATA_DIR" "$MOKREW_DEFAULT_WORKSPACE_DIR" "$MOKREW_ONBOARDING"\n', { mode: 0o755 });
    const [normal, dev, guided] = stageLocalLaunchers(home, 'test-app', platform);
    const launch = (entry, extra) => execFileSync(entry, { encoding: 'utf8', env: { HOME: home, PATH: process.env.PATH, ...extra } });
    const workspace = join(home, platform === 'darwin' ? 'Documents' : '', 'mokrew-dev');
    const shared = join(home, '.mokrew-dev') + '\n' + workspace + '\n';
    assert.equal(launch(normal), '\n\nauto\n');
    assert.equal(launch(dev), shared + '0\n');
    assert.equal(launch(guided), shared + '1\n');
    assert.equal(launch(guided, { MOKREW_ONBOARDING: '0' }), shared + '0\n');
    assert.equal(launch(dev, { MOKREW_DEFAULT_WORKSPACE_DIR: home, MOKREW_ONBOARDING: 'auto' }),
      join(home, '.mokrew-dev') + '\n' + home + '\nauto\n');
  }
});

test('correcting the dev default keeps the session and private storage boundary across restarts', async t => {
  const home = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-dev-workspace-')));
  const data = join(home, '.mokrew-dev');
  const old = join(data, 'workspace');
  const target = join(home, 'Documents', 'mokrew-dev');
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  let runtime;
  t.after(async () => {
    await runtime?.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(home, { recursive: true, force: true });
  });
  const open = async directory => {
    await runtime?.close();
    process.env.MOKREW_DEFAULT_WORKSPACE_DIR = directory;
    runtime = new RunningTree(data);
    await runtime.prepare();
    const state = runtime.snapshot();
    return state.workspaces.find(item => item.id === state.defaultWorkspaceId);
  };
  const original = await open(old);
  const session = await runtime.dispatch('session.new', { name: 'Retained conversation', workspace: original.id });
  const existing = join(old, 'existing.txt');
  writeFileSync(existing, 'keep');
  assert.equal((await open(target)).path, old);
  assert.equal(readFileSync(existing, 'utf8'), 'keep');
  rmSync(existing);
  const corrected = await open(target);
  assert.equal(corrected.id, original.id);
  assert.equal(corrected.path, target);
  assert.equal(runtime.snapshot().sessions.find(item => item.id === session.id).workspaceId, original.id);
  writeFileSync(join(target, 'sample.txt'), 'test');
  const invoke = (name, input) => runtime.dispatch('tool.invoke', { name, input, session: session.id });
  assert.equal((await invoke('file_list', { path: '.' })).value[0].name, 'sample.txt');
  const command = windows ? 'cd' : 'pwd';
  assert.equal((await invoke('terminal_run', { command })).text.trim(), target);
  assert.equal((await runtime.dispatch('workspace.browse', { workspace: original.id })).path, target);
  await assert.rejects(invoke('file_list', { path: data }), /运行端数据目录/);
  await assert.rejects(invoke('terminal_run', { command, cwd: data }), /运行端数据目录/);
  assert.equal((await open(join(home, 'some-other-default'))).path, target);
});

async function fixture(run) {
  const root = realpathSync.native(mkdtempSync(join(tmpdir(), 'mokrew-local-files-')));
  const project = join(root, 'project');
  const data = join(root, 'runtime');
  mkdirSync(project);
  const previous = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
  let runtime = new RunningTree(data);
  try {
    const call = (action, args) => runtime.dispatch(action, args);
    const workspace = await call('workspace.add', { path: project, name: 'Local files' });
    const first = await call('session.new', { workspace: workspace.id, name: 'First' });
    const second = await call('session.new', { workspace: workspace.id, name: 'Second' });
    const restart = async () => {
      await runtime.close();
      runtime = new RunningTree(data);
      await runtime.prepare();
    };
    await run({ call, project, workspace, first, second, restart, runtime: () => runtime });
  } finally {
    await runtime.close();
    if (previous === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = previous;
    rmSync(root, { recursive: true, force: true });
  }
}

test('the default only applies to unscoped chats and never moves existing sessions or home drafts', () => fixture(
  async ({ call, project, workspace, first, restart, runtime }) => {
    const original = runtime().snapshot().defaultWorkspaceId;
    const before = await call('session.new', { name: 'Before changing default' });
    assert.equal(before.workspaceId, original);
    await call('workspace.select', { id: original });
    const slot = id => 'new:workspace:' + id;
    const home = { kind: 'composer', workspace: original, value: { text: 'Original draft', references: [] } };
    await assert.rejects(call('workbench.save', { ...home, slot: slot(workspace.id) }), /草稿位置/);
    await call('workbench.save', { ...home, slot: slot(original) });
    await call('workbench.save', { kind: 'composer', workspace: workspace.id, slot: slot(workspace.id), value: { text: 'Project draft' } });
    const count = runtime().snapshot().workspaces.length;
    assert.equal((await call('workspace.add', { path: project, makeDefault: true })).id, workspace.id);
    assert.equal(runtime().snapshot().workspaces.length, count);
    await assert.rejects(call('workspace.add', { path: runtime().directory, makeDefault: true }), /运行端数据目录/);
    await assert.rejects(call('workspace.delete', { id: workspace.id }), /默认工作区/);
    await restart();
    const state = runtime().snapshot();
    assert.equal(state.defaultWorkspaceId, workspace.id);
    assert.equal(state.selectedWorkspaceId, original);
    for (const session of [before, first]) {
      assert.equal(state.sessions.find(item => item.id === session.id).workspaceId, session.workspaceId);
    }
    for (const id of [original, workspace.id, undefined]) {
      assert.equal((await call('session.new', { workspace: id })).workspaceId, id ?? workspace.id);
    }
    const drafts = await call('workbench.list');
    const old = drafts.find(item => item.slot === slot(original));
    assert.equal(old.value.text, 'Original draft');
    assert.equal(drafts.find(item => item.slot === slot(workspace.id)).value.text, 'Project draft');
    const edit = { kind: 'composer', workspace: original, slot: old.slot, value: { text: 'Edited draft' } };
    await assert.rejects(call('workbench.save', { ...edit, composerRevision: 0 }), /其他窗口/);
    await call('workbench.save', { ...edit, composerRevision: old.revision });
    const path = join(project, 'new default');
    mkdirSync(path);
    const added = await call('workspace.add', { path, makeDefault: true });
    await restart();
    assert.equal(runtime().snapshot().defaultWorkspaceId, added.id);
    assert.equal((await call('session.new', { workspace: original })).workspaceId, original);
    assert.equal((await call('session.new', { workspace: workspace.id })).workspaceId, workspace.id);
    assert.equal((await call('session.new', {})).workspaceId, added.id);
    const after = await call('workbench.list');
    assert.equal(after.length, 2);
    assert.equal(after.find(item => item.slot === slot(original)).value.text, 'Edited draft');
    assert.equal(after.find(item => item.slot === slot(workspace.id)).value.text, 'Project draft');
  }));

test('local previews are shared by canonical path without a durable copy, and editor preferences survive restart', () => fixture(
  async ({ call, project, first, second, restart, runtime }) => {
    const linkedProject = join(dirname(project), 'linked project');
    if (windows) symlinkSync(project, linkedProject, 'junction');
    for (const format of ['docx', 'xlsx', 'pptx', 'pdf']) {
      const path = join(project, 'original.' + format);
      await call('tool.invoke', { name: 'document_create', session: first.id, input: { path } });
      const firstView = { session: first.id, editor: true, ...(format === 'pptx' && { pptxEditorClient: randomUUID() }) };
      const secondView = { session: second.id, editor: true, ...(format === 'pptx' && { pptxEditorClient: randomUUID() }) };
      if (format === 'pptx') {
        await assert.rejects(call('document.open', { path, session: first.id, editor: true }), /持有者标识/);
      }
      const one = await call('document.open', { path, ...firstView });
      const two = await call('document.open', { path: 'original.' + format, ...secondView });
      // PDF pins the working AST to the editor owner. Aliases within that
      // owner share the AST, an unrelated chat must use a separate draft.
      if (format === 'pdf') assert.notEqual(two.id, one.id);
      else assert.equal(two.id, one.id);
      const caseAlias = join(project, 'Original.' + format);
      if (existsSync(caseAlias)) {
        const inspected = await call('tool.invoke', { name: 'file_inspect', session: second.id, input: { path: caseAlias } });
        assert.equal(inspected.value.path, path);
        assert.equal((await call('document.open', { path: caseAlias, ...secondView })).id, two.id);
      }
      const alias = windows ? join(linkedProject, basename(path)) : join(project, 'alias.' + format);
      if (!windows) symlinkSync(path, alias);
      assert.equal((await call('document.open', { path: alias, ...secondView })).id, two.id);
      await call('document.mode', { id: two.id, session: second.id, edit: true });
      assert.equal((await call('document.status', { id: two.id, session: second.id })).mode, 'edit');
      assert.equal((await call('document.status', { id: one.id, session: first.id })).mode, format === 'pdf' ? 'read' : 'edit');
      const agent = await call('tool.invoke', { name: 'document_open', session: first.id, input: { path } });
      assert.notEqual(agent.value.id, one.id);
      assert.equal(agent.views[0].path, path);
      await assert.rejects(call('tool.invoke', { name: 'document_read', session: first.id, input: { id: two.id } }), /Agent/);
    }
    assert.deepEqual(readdirSync(runtime().store.paths.documents), []);
    const picture = join(project, 'large-preview.png');
    const imageBytes = Buffer.alloc(96 * 1024, 65);
    Buffer.from('89504e470d0a1a0a', 'hex').copy(imageBytes);
    writeFileSync(picture, imageBytes);
    const preview = await call('tool.invoke', { name: 'file_inspect', session: first.id, input: { path: picture, preview: true } });
    assert.deepEqual(Buffer.from(preview.value.base64, 'base64'), imageBytes);
    assert.equal(runtime().store.read().resources.length, 0);
    await call('settings.set', { values: { appearance: { editorModes: { pdf: 'edit' } } } });
    await call('settings.set', { values: { appearance: { editorModes: { markdown: 'read' } } } });
    await restart();
    assert.deepEqual((await call('settings.get', { key: 'appearance' })).editorModes, { pdf: 'edit', markdown: 'read' });
    const one = await call('document.open', { path: 'original.docx', session: first.id, editor: true });
    assert.equal((await call('document.open', { path: 'original.docx', session: second.id, editor: true })).id, one.id);
    assert.deepEqual(readdirSync(runtime().store.paths.documents), []);
  }));

test('independent drafts retain their edits across restarts and share a recovery base until the last draft is discarded', () => fixture(
  async ({ call, project, first, second, restart, runtime }) => {
    const path = join(project, 'draft.docx');
    await call('tool.invoke', { name: 'document_create', session: first.id, input: { path } });
    const handles = [];
    for (const [session, text] of [[first, 'First unsaved draft'], [second, 'Second unsaved draft']]) {
      const opened = await call('document.open', { path, session: session.id });
      const scope = { id: opened.id, session: session.id };
      await call('document.mode', { ...scope, edit: true });
      await call('document.command', { ...scope, command: { kind: 'word.insertParagraph', text } });
      handles.push({ scope, text });
    }
    const folder = runtime().store.paths.documents;
    assert.equal(readdirSync(folder).length, 1);
    const bases = runtime().store.read().documents.map(entry => entry.recoveryBase);
    assert.deepEqual(bases, [readdirSync(folder)[0], readdirSync(folder)[0]]);
    await restart();
    assert.equal(readdirSync(folder).length, 1);
    rmSync(path);
    for (const { scope, text } of handles) {
      const result = await call('document.preview', { ...scope, view: 'workbench' });
      assert.equal(result.document.dirty, true);
      assert.ok(JSON.stringify(result.content.word).includes(text));
    }
    await call('document.discard', handles[0].scope);
    assert.equal(readdirSync(folder).length, 1);
    await call('document.discard', handles[1].scope);
    assert.deepEqual(readdirSync(folder), []);
  }));

test('file bodies in conversations and attachment bytes are deduplicated without affecting replay', () => fixture(
  async ({ call, project, first, second, restart, runtime }) => {
    const body = 'Deduplicated file body\n'.repeat(4_000);
    const path = join(project, 'attachment.txt');
    writeFileSync(path, body);
    const firstAsset = await call('resource.import', { path, workspace: first.workspaceId });
    const secondAsset = await call('resource.import', { path, workspace: second.workspaceId });
    assert.notEqual(firstAsset.id, secondAsset.id);
    assert.equal(firstAsset.path, secondAsset.path);
    const references = [{ kind: 'skill', id: 'one', name: 'One', content: body }];
    const text = 'Read and use this file.';
    const prompt = '[SKILL MUST USE]\n' + JSON.stringify({ id: 'one', name: 'One', content: body })
      + '\n[/SKILL MUST USE]\n\n[USER REQUEST]\n' + text + '\n[/USER REQUEST]';
    runtime().store.write(state => state.sessions.forEach((session, index) => {
      const input = { requestId: 'input-' + index, text, references, prompt, referenceText: [], source: { kind: 'user' }, at: session.createdAt };
      const output = { id: 'read-' + index, name: 'file_read', state: 'done', input: { path }, result: { ok: true, text: body } };
      const write = { id: 'write-' + index, name: 'file_write', state: 'done', input: { path, content: body } };
      session.turns.push({ id: 'turn-' + index, input, steps: [{ kind: 'assistant', text: '', tools: [output, write] }],
        status: 'complete', stage: 'model', supplements: [], cancelledSupplements: [], children: [], startedAt: session.createdAt });
      state.effects.push({ sessionId: session.id, turnId: 'turn-' + index, callId: write.id, tool: write.name, input: write.input });
    }));
    const database = new DatabaseSync(runtime().store.paths.app, { readOnly: true });
    try {
      const stored = database.prepare("SELECT value FROM records WHERE collection='file-content'").all();
      assert.equal(stored.filter(row => JSON.parse(row.value) === body).length, 1);
    } finally { database.close() }
    await restart();
    for (const session of runtime().store.read().sessions) {
      const turn = session.turns[0];
      assert.equal(turn.input.prompt, prompt);
      assert.equal(turn.steps[0].tools[0].result.text, body);
      assert.equal(turn.steps[0].tools[1].input.content, body);
    }
    assert.ok(runtime().store.read().effects.every(effect => effect.input.content === body));
  }));

test('composer references are validated on the runtime and materialized from locators at send time', () => fixture(
  async ({ call, project, first, workspace, runtime }) => {
    const path = join(project, 'reference.txt');
    const contents = 'outside selection\r\n中文😀 selected here\r\nprivate remainder';
    const hash = text => createHash('sha256').update(text).digest('hex');
    writeFileSync(path, contents);
    const scope = { session: first.id };
    const validate = references => call('reference.validate', { ...scope, references });
    const draft = { ...scope, kind: 'message' };
    const file = { kind: 'file', path: 'reference.txt' };
    const directory = { kind: 'directory', path: '.' };
    await assert.rejects(validate([{ ...file, path: 'missing.txt' }]), /不存在/);
    await assert.rejects(validate([{ ...file, kind: 'directory' }]), /请选择目录/);
    await assert.rejects(validate([{ kind: 'file', path: '.' }]), /请选择文件/);
    await assert.rejects(validate([{ kind: 'skill', id: 'missing-skill' }]), /技能/);
    await assert.rejects(validate([{ kind: 'resource', id: 'missing-result' }]), /资源/);
    const [verifiedFile, verifiedDirectory] = await validate([file, directory]);
    assert.equal(verifiedFile.path, path);
    assert.equal(verifiedDirectory.path, project);
    assert.equal((await call('draft.attach', { ...draft, references: [file] })).references[0].path, path);
    rmSync(path);
    await assert.rejects(call('draft.submit', draft), /不存在/);
    assert.equal((await call('draft.show', draft)).references[0].path, path);
    writeFileSync(path, contents);

    const skillPath = join(runtime().store.paths.skills, 'draft-reference');
    mkdirSync(skillPath, { recursive: true });
    writeFileSync(join(skillPath, 'SKILL.md'), '---\nname: Reference fixture\n---\nRuntime skill instructions.\n');
    const selection = { kind: 'text', path, version: hash(contents), start: { line: 2, column: 5 }, end: { line: 2, column: 19 } };
    const supplied = [{ ...selection, excerpt: 'untrusted selection' }, { kind: 'skill', id: 'draft-reference', content: 'untrusted skill' }];
    const validated = await validate(supplied);
    assert.equal(validated[0].excerpt, undefined);
    assert.equal(validated[1].content, undefined);
    const slot = JSON.stringify(['local-file', path]);
    const unsaved = 'Unsaved selection';
    await call('workbench.save', { kind: 'editor', slot, file: true, value: {
      version: selection.version, draft: { base: contents, start: 0, end: contents.length, replacement: unsaved },
    } });
    const draftSelection = { ...selection, draftVersion: hash(unsaved), start: { line: 1, column: 1 }, end: { line: 1, column: 8 } };
    assert.equal((await validate([draftSelection]))[0].excerpt, undefined);
    const stored = await call('workbench.save', { ...scope, kind: 'composer', slot: first.id, value: { text: 'Use the selection', references: supplied } });
    assert.doesNotMatch(JSON.stringify(stored.value), /untrusted/);
    const sent = await call('message.send', { ...scope, text: 'Use the selection',
      references: [...supplied, draftSelection, verifiedFile], composer: { key: stored.key, revision: stored.revision } });
    const { turn } = await call('message.wait', { requestId: sent.requestId });
    assert.equal(turn.input.references[0].excerpt, ' selected here');
    assert.equal(turn.input.references[2].excerpt, 'Unsaved');
    assert.match(turn.input.prompt, /\[SKILL MUST USE\][\s\S]*Runtime skill instructions/);
    assert.doesNotMatch(turn.input.prompt, /untrusted|private remainder|outside selection/);
    assert.equal(turn.input.references[3].workspaceId, workspace.id);
    writeFileSync(path, 'A different version');
    await assert.rejects(call('message.send', { ...scope, references: [selection] }), /已变化/);

  }));
