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
import test from 'node:test';
import { runtimeDependencies } from '../scripts/package-runtime.mjs';
import { runtimeModules } from '../scripts/runtime-modules.mjs';

const manifest = {
  name: '@example/format', type: 'module', version: '1.0.0',
  scripts: { build: 'build' }, devDependencies: { generator: '1' },
  mokrew: { developmentExports: ['./catalogue'], processEntries: ['dist/worker.js'] },
  exports: {
    '.': { default: './dist/main.js', types: './src/main.ts' },
    './catalogue': { default: './dist/commands.js' },
    './model': { types: './src/model.ts' },
  },
};
const root = { entry: './dist/main.js', children: [
  { declaration: { entry: './dist/helper/index.js', children: [
    { declaration: { entry: './dist/sub/index.js' } },
  ] } },
] };
function links() {
  return new Map([
    ['dist/main.js', []], ['dist/commands.js', []], ['dist/unused.js', []],
    ['dist/helper/index.js', []], ['dist/sub/index.js', ['dist/group.js']],
    ['dist/group.js', ['dist/sub/index.js']], ['dist/worker.js', ['dist/file.js']], ['dist/file.js', []],
  ]);
}

function installed(imports) {
  return runtimeModules(new Map([[manifest.name, { manifest, part: { declaration: root }, imports }]]), true).get(manifest.name);
}

test('a delivery includes nested entries, worker programs and their transitive runtime dependencies', () => {
  const { entries, metadata } = installed(links());
  assert.deepEqual([...entries].sort(), ['dist/main.js', 'dist/helper/index.js', 'dist/sub/index.js',
    'dist/group.js', 'dist/worker.js', 'dist/file.js'].sort());
  assert.deepEqual(metadata.exports, { '.': {default: './dist/main.js'} });
  assert.ok(!('scripts' in metadata) && !('devDependencies' in metadata));
  assert.ok(manifest.exports['./catalogue']);
});

test('an unresolved entry, dangling internal dependency or build-only import fails before publication', () => {
  for(const key of ['dist/main.js', 'dist/sub/index.js', 'dist/worker.js', 'dist/file.js']) {
    const graph = links();
    graph.delete(key);
    assert.throws(() => installed(graph), /入口缺失/);
  }
  const graph = links();
  graph.get('dist/file.js').push('dist/commands.js');
  assert.throws(() => installed(graph), /依赖开发入口/);
});

test('packaging selects only installed workspaces and follows nested, peer, optional and cyclic dependencies', () => {
  const target = { platform: 'darwin', arch: 'arm64' };
  const workspace = { name: '@mokrew/editor', version: '1', dependencies: { text: '2', picture: '1', electron: '1' } };
  const packages = {
    'node_modules/@mokrew/editor': { link: true, resolved: 'packages/editor' },
    'packages/editor': workspace,
    'packages/editor/node_modules/text': { version: '2', dependencies: { common: '1' } },
    'node_modules/text': { version: '1' },
    'node_modules/picture': { version: '1', dependencies: { text: '1', common: '1' },
      peerDependencies: { optionalFont: '1', pdf: '1' }, peerDependenciesMeta: { optionalFont: { optional: true } },
      optionalDependencies: { linux: '1', mac: '1' } },
    'node_modules/picture/node_modules/text': { version: '1' },
    'node_modules/common': { version: '1', dependencies: { picture: '1' } },
    'node_modules/linux': { version: '1', os: ['linux'] },
    'node_modules/mac': { version: '1', os: ['darwin'], cpu: ['arm64'] },
    'node_modules/pdf': { version: '1' },
    'node_modules/unused': { version: '1' },
  };
  const chosen = runtimeDependencies(packages, [workspace], target);
  assert.deepEqual(chosen.map(row => row.to).sort(), [
    'node_modules/@mokrew/editor/node_modules/text', 'node_modules/common', 'node_modules/mac',
    'node_modules/pdf', 'node_modules/picture', 'node_modules/picture/node_modules/text',
  ]);
  assert.equal(chosen.find(row => row.entry.version === '2').from, 'packages/editor/node_modules/text');
  assert.deepEqual(runtimeDependencies(packages, [], target), []);
  assert.throws(() => runtimeDependencies(packages, [{ ...workspace, version: '2' }], target), /不一致/);
  for (const dep of [{ dev: true }, { link: true }, { os: ['linux'] }, undefined]) {
    assert.throws(() => runtimeDependencies({ ...packages, 'node_modules/pdf': dep }, [workspace], target), /运行依赖/);
  }
});

test('only reachable consumers can pull shared exports into an installation', () => {
  const library = {
    name: '@example/library', type: 'module', version: '1', mokrew: { linkedExports: true },
    exports: { './used': { default: './dist/public.js' }, './private': { default: './dist/unused.js' } },
  };
  const imports = links();
  imports.get('dist/unused.js').push({ dependency: library.name, key: './private' });
  const staged = new Map([
    [library.name, { manifest: library, imports: new Map([
      ['dist/public.js', ['dist/helper.js']], ['dist/helper.js', ['dist/public.js']], ['dist/unused.js', []],
    ]) }],
    [manifest.name, { manifest, part: { declaration: root }, imports }],
  ]);
  assert.equal(runtimeModules(staged, true).get(library.name).entries.size, 0);
  imports.get('dist/sub/index.js').push({ dependency: library.name, key: './used' });
  const result = runtimeModules(staged, true).get(library.name);
  assert.deepEqual([...result.entries].sort(), ['dist/helper.js', 'dist/public.js']);
  assert.deepEqual(Object.keys(result.metadata.exports), ['./used']);
  staged.get(library.name).imports.delete('dist/helper.js');
  assert.throws(() => runtimeModules(staged, true), /入口缺失/);
});

test('packaging private libraries checks the installed owner and the exact locked declaration', () => {
  const target = { platform:'darwin', arch:'arm64' };
  const owner = { name:'@mokrew/editor', version:'1', dependencies:{'@mokrew/text-core':'2'} };
  const lib = { name:'@mokrew/text-core', version:'2', dependencies:{ font:'1' } };
  const path = 'packages/editor/libraries/text-core';
  const lock = {
    'node_modules/@mokrew/editor': { link:true, resolved:'packages/editor' },
    'packages/editor': owner,
    'node_modules/@mokrew/text-core': { link:true, resolved:path },
    [path]: lib,
    [path + '/node_modules/font']: { version:'1' },
  };
  assert.deepEqual(runtimeDependencies(lock, [owner, lib], target).map(d => d.to),
    ['node_modules/@mokrew/text-core/node_modules/font']);
  assert.throws(() => runtimeDependencies(lock, [lib], target), /所属包/u);
  assert.throws(() => runtimeDependencies(lock, [{...owner, dependencies:{}}, lib], target), /所属包/u);
  assert.throws(() => runtimeDependencies({...lock, 'packages/editor':{...owner, dependencies:{'@mokrew/text-core':'1'}}},
    [owner, lib], target), /所属包/u);
  for (const resolved of ['packages/editor/../text-core', 'packages/editor/libraries/wrong', 'packages/editor/libraries/text-core/more']) {
    assert.throws(() => runtimeDependencies({...lock, [resolved]:lib, 'node_modules/@mokrew/text-core':{link:true,resolved}},
      [owner, lib], target), /不一致/u);
  }
});
