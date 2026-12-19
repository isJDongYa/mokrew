import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, realpathSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, posix as path } from 'node:path';
import { test } from 'node:test';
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

test('the installed document skill links every format, selector and command reference through skill_read', async t => {
  const root = realpathSync(mkdtempSync(join(tmpdir(), 'mokrew-document-skill-')));
  const runtime = new RunningTree(join(root, 'state'));
  t.after(async () => {
    await runtime.close();
    rmSync(root, { recursive: true, force: true });
  });
  const { documentContracts } = await import('../dist/tree/node_modules/@mokrew/growth.documents/dist/tools/contracts.js');
  const skill = (await runtime.dispatch('skill.list')).find(item => item.id === 'document');
  assert.equal(skill.scope, 'bundled');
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
  await assert.rejects(read('../SKILL.md'));
});
