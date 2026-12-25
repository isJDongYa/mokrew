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
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, posix as path } from 'node:path';
import { test } from 'node:test';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { RunningTree } from '../dist/tree/node_modules/@mokrew/tree/dist/startup.js';

test('global skill bundles open through the normal editor and constrain reads to package files', { timeout: 25_000 }, async t => {
  const temp = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-global-skills-')));
  const original = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(temp, 'default');
  const runtime = new RunningTree(join(temp, 'state'));
  t.after(async () => {
    await runtime.close();
    if (original === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = original;
    rmSync(temp, { recursive: true, force: true });
  });
  const appData = runtime.store.directory;
  const root = join(appData, 'data', 'skills', 'global-package');
  const main = join(root, 'SKILL.md');
  const reference = join(root, 'references', 'guide.md');
  const contents = '---\nname: Global package\ndescription: >-\n  A folded skill description\n  with two lines.\n---\n\n[Guide](references/guide.md)\n';
  mkdirSync(join(root, 'agents'), { recursive: true });
  mkdirSync(join(root, 'references'));
  writeFileSync(main, contents);
  writeFileSync(reference, '# Package guide\n');
  writeFileSync(join(root, 'agents', 'openai.yaml'), 'interface:\n  display_name: Global fixture\n');
  writeFileSync(join(appData, 'data', 'skills', 'loose.md'), '# A loose Markdown file\n');
  const workspace = join(temp, 'project');
  const scoped = join(workspace, '.mokrew', 'skills', 'local-package');
  mkdirSync(scoped, { recursive: true });
  writeFileSync(join(scoped, 'SKILL.md'), '---\nname: Local fixture\ndescription: Scoped\n---\nWorkspace skill\n');
  const project = await runtime.dispatch('workspace.add', { path: workspace });
  await runtime.dispatch('workspace.select', { id: project.id });
  const all = await runtime.dispatch('skill.list');
  assert.ok(!all.some(item => item.id === 'local-package'));
  const global = await runtime.dispatch('skill.list', { scope: 'global' });
  assert.deepEqual(global.filter(item => item.scope === 'user'), [{
    id: 'global-package', name: 'Global package', description: 'A folded skill description with two lines.', scope: 'user', path: main,
  }]);
  assert.ok(!global.some(item => item.id === 'local-package' || item.id === 'loose'));
  const entries = await runtime.dispatch('skill.files', { id: 'global-package' });
  assert.deepEqual(entries.map(entry => [entry.relativePath, entry.kind]), [
    ['agents', 'directory'], ['references', 'directory'], ['SKILL.md', 'file'],
  ]);
  assert.deepEqual(await runtime.dispatch('skill.files', { id: 'global-package', directory: 'references' }), [
    { name: 'guide.md', relativePath: 'references/guide.md', path: reference, kind: 'file' },
  ]);
  const tool = (name, input) => runtime.dispatch('tool.invoke', { name, input });
  assert.equal((await tool('file_inspect', { path: main, preview: true })).value.kind, 'text');
  assert.equal((await tool('file_inspect', { path: 'references/guide.md', relativeTo: main, workspaceOnly: true })).value.path, reference);
  const opened = await tool('file_read', { path: main });
  assert.equal(opened.text, contents);
  const revised = contents.replace('Global package', 'Edited global package');
  await tool('file_write', { path: main, mode: 'replace', content: revised, version: opened.value.version });
  assert.equal(readFileSync(main, 'utf8'), revised);
  assert.equal((await runtime.dispatch('skill.show', { id: 'global-package', scope: 'global' })).name, 'Edited global package');
  await assert.rejects(tool('file_write', { path: main, mode: 'replace', content: contents, version: opened.value.version }), /外部修改/u);
  await assert.rejects(tool('file_read', { path: join(appData, 'data', 'app.sqlite3') }), /专用/u);
  await assert.rejects(runtime.dispatch('skill.files', { id: 'global-package', directory: '../../' }), /技能目录/u);
  await assert.rejects(tool('file_inspect', { path: '../../state.json', relativeTo: main }), /同一个包/u);
  if (process.platform !== 'win32') {
    const alias = join(root, 'secret.md');
    symlinkSync(join(appData, 'data', 'app.sqlite3'), alias);
    await assert.rejects(tool('file_read', { path: alias }), /专用/u);
    assert.ok(!(await runtime.dispatch('skill.files', { id: 'global-package' })).some(entry => entry.name === 'secret.md'));
  }
});

async function readBundledSkill(runtime, id) {
  const skill = (await runtime.dispatch('skill.list')).find(item => item.id === id);
  assert.equal(skill?.scope, 'bundled', id);
  assert.ok(skill.description, id);
  const read = file => runtime.dispatch('tool.invoke', {
    name: 'skill_read', input: { id: skill.id, ...(file === 'SKILL.md' ? {} : { path: file }) },
  });
  const visited = new Map();
  const pending = new Set(['SKILL.md']);
  for (const file of pending) {
    const result = await read(file);
    assert.equal(result.ok, true, file);
    assert.equal(result.detailResource, undefined, file);
    assert.ok(Buffer.byteLength(result.text) < 6400, file);
    visited.set(file, result.text);
    for (const [, link] of result.text.matchAll(/\]\(([^)]+\.md)\)/gu)) {
      pending.add(path.join(path.dirname(file), link));
    }
  }
  const files = readdirSync(join(skill.path, '..'), { recursive: true }).filter(file => file.endsWith('.md'));
  assert.deepEqual([...visited.keys()].sort(), files.map(file => file.replaceAll('\\', '/')).sort());
  assert.ok(Buffer.byteLength(visited.get('SKILL.md')) < 1800);
  await assert.rejects(read('../SKILL.md'));
  return visited;
}

test('the installed document skill links every format, selector and command reference through skill_read', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-document-skill-')));
  const runtime = new RunningTree(join(root, 'state'));
  t.after(async () => {
    await runtime.close();
    rmSync(root, { recursive: true, force: true });
  });
  const { documentContracts } = await import('../dist/tree/node_modules/@mokrew/growth.documents/dist/tools/contracts.js');
  const visited = await readBundledSkill(runtime, 'document');
  for (const format of ['docx','xlsx','pptx','pdf']) {
    const guide = visited.get(format + '/guide.md');
    const examples = [...guide.matchAll(/```json\n(.*?)\n```/gsu)].map(match => JSON.parse(match[1]));
    assert.equal(examples.length, 2);
    assert.ok(examples[1].command?.kind || examples[1].edit?.operation);
    const selector = format === 'docx' ? 'word' : format;
    const { properties } = documentContracts.document_read.properties[selector];
    const reference = [...visited].filter(([key]) => key.startsWith(format + '/fields')).map(([, text]) => text).join('\n');
    for (const key of [...Object.keys(properties), ...properties.scope.enum]) {
      assert.ok(reference.includes(key), format + '.' + key);
    }
    const recipes = ['guide', 'edit', 'review', ...(format === 'pdf' ? ['inspect'] : [])]
      .map(topic => visited.get(format + '/' + topic + '.md')).join('\n');
    for (const scope of properties.scope.enum) assert.ok(recipes.includes(scope), format + '.' + scope);
  }
  assert.ok(![...visited.values()].some(text => text.includes('workbook.importWorksheet')));
});

test('the bundled growth skill supplies installable process and browser examples through skill_read', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-growth-skill-')));
  const original = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'workspace');
  t.after(() => {
    if (original === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = original;
    rmSync(root, { recursive: true, force: true });
  });
  const host = await Host.open(join(root, 'state'), { port: 0 });
  const { runtime } = host;
  try {
    const guides = await readBundledSkill(runtime, 'growth');
    const tool = (name, input) => runtime.dispatch('tool.invoke', { name, input });
    await assert.rejects(tool('skill_edit', { id: 'growth', body: 'overwrite' }), /只读/u);
    async function installExample(page, trust = false) {
      const folder = join(root, path.basename(page, '.md'));
      for (const [, file, source] of guides.get(page).matchAll(/^### `([\w./-]+)`\n\n```(?:js|json)\n(.*?)\n```/gmsu)) {
        assert.ok(!file.split('/').includes('..'));
        mkdirSync(join(folder, path.dirname(file)), { recursive: true });
        writeFileSync(join(folder, file), source);
      }
      const { evidence, id } = await runtime.dispatch('growth.inspect', { path: folder });
      const report = await runtime.dispatch('growth.install', { path: folder, evidence, trust });
      assert.equal(report.restart, false);
      return { id, evidence };
    }
    const stats = await installExample('process.md');
    const result = await tool('text_stats_measure', { text: '墨伴\nA' });
    assert.deepEqual(result.value, { codePoints: 4, lines: 2 });
    const measure = text => runtime.dispatch('growth.invoke', { growth: stats.id, action: 'measure', input: { text } });
    assert.deepEqual(await measure(''), { codePoints: 0, lines: 0 });
    await assert.rejects(measure(123), /text/u);
    await runtime.dispatch('growth.disable', stats);
    assert.ok(!runtime.tools.available().some(item => item.name === 'text_stats_measure'));

    const panel = await installExample('ui.md', true);
    const increment = () => runtime.dispatch('growth.invoke', { growth: panel.id, action: 'counter' });
    assert.equal(await increment(), 1);
    assert.equal(await increment(), 2);
    const script = () => fetch(new URL('/_ui/demo-counter/index.js', host.address.url),
      { headers: { authorization: 'Bearer ' + host.token } });
    assert.equal(await (await script()).text(), readFileSync(join(root, 'ui/dist/ui/index.js'), 'utf8'));
    await runtime.dispatch('growth.disable', panel);
    assert.equal((await script()).status, 404);
  } finally { await host.close() }
});

test('the bundled system-prompt skill creates bilingual templates that render against the session workspace', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-system-prompt-skill-')));
  const original = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
  process.env.MOKREW_DEFAULT_WORKSPACE_DIR = join(root, 'default');
  const runtime = new RunningTree(join(root, 'state'));
  t.after(async () => {
    await runtime.close();
    if (original === undefined) delete process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    else process.env.MOKREW_DEFAULT_WORKSPACE_DIR = original;
    rmSync(root, { recursive: true, force: true });
  });

  const guides = await readBundledSkill(runtime, 'system-prompt');
  const tool = (name, input = {}) => runtime.dispatch('tool.invoke', { name, input });
  await assert.rejects(tool('skill_edit', { id: 'system-prompt', body: 'overwrite' }), /只读/u);
  const variables = (await tool('prompt_variables')).value;
  const rendering = guides.get('rendering.md');
  for (const { name } of variables) assert.ok(rendering.includes('{{ ' + name + ' }}'), name);

  const metadata = JSON.parse(guides.get('library.md').match(/```json\n(.*?)\n```/su)[1]);
  const { id } = metadata;
  const example = language => guides.get('examples/PROMPT.' + language + '.md');
  const read = language => tool('prompt_read', { id, language, exact: true });
  const created = await tool('prompt_create', { ...metadata, body: example(metadata.language) });
  assert.equal(created.value.source, 'user');
  await tool('prompt_edit', { id, language: 'en', entryVersion: created.value.entryVersion, body: example('en') });
  const project = join(root, 'Local Project');
  mkdirSync(project);
  const workspace = await runtime.dispatch('workspace.add', { path: project });
  const virtual = { id: 'virtual', name: 'Remote notes' };
  const templates = runtime.tree.startById('mokrew.templates');
  for (const [language, variant] of [['zh-CN', 'zh-CN'], ['en-US', 'en']]) {
    assert.equal((await read(variant)).text, example(variant));
    const session = await runtime.dispatch('session.new', { workspace: workspace.id, template: id, language });
    assert.equal(session.template.language, variant);
    const render = target => templates.renderPrompt(session, target, '0.1.0');
    const local = render(workspace);
    const remote = render(virtual);
    const unbound = render(undefined);
    assert.ok(local.includes(workspace.path));
    assert.ok(remote.includes(virtual.name));
    assert.ok(!remote.includes(workspace.path));
    assert.ok(!unbound.includes(virtual.name));
    assert.notEqual(remote, unbound);
    for (const result of [local, remote, unbound]) {
      assert.ok(result.includes(language));
      assert.ok(!result.includes('{{'));
      assert.ok(!result.includes('undefined'));
    }
  }

  const session = await runtime.dispatch('session.new', { template: id, language: 'en-US' });
  const current = await read('en');
  const snippet = rendering.match(/```markdown\n(.*?)\n```/su)[1];
  await tool('prompt_edit', { id, language: 'en', version: current.value.version,
    entryVersion: current.value.entryVersion, body: snippet + '\n\\{{ example }}{{#if session.instructions}}unexpected{{/if}}' });
  const updated = templates.renderPrompt(session, workspace, '0.1.0');
  assert.ok(updated.includes(workspace.path));
  assert.ok(updated.endsWith('{{ example }}'));
  assert.equal((await read('zh-CN')).text, example('zh-CN'));
});
