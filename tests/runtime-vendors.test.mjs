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
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { createRequire } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { read, root } from '../scripts/license-policy.mjs';
import { runtimeDependencies } from '../scripts/package-runtime.mjs';
import { copyVendorFiles, writeRuntimeManifest } from '../scripts/runtime-vendors.mjs';

const lock = read(join(root, 'package-lock.json')).packages;
const target = { platform: process.platform, arch: process.arch };
const workspaces = ['growth.web', 'growth.mcp', 'document', 'growth.document.pdf', 'sand.process']
  .map(name => lock['packages/' + name]);

test('the release omits only the audited dependency edges, across platforms', () => {
  for (const [platform, arch] of [['darwin', 'arm64'], ['darwin', 'x64'], ['linux', 'x64'], ['linux', 'arm64'], ['win32', 'x64']]) {
    const names = new Set(runtimeDependencies(lock, workspaces, { platform, arch }).map(item => item.name));
    for (const name of ['commander', 'node-addon-api', 'adler-32', 'crc-32', 'require-from-string', '@types/trusted-types']) {
      assert.ok(!names.has(name), platform + ' ' + name);
    }
    for (const name of ['katex', 'node-pty', 'cfb', 'ajv', 'bidi-js', 'dompurify', 'zod']) assert.ok(names.has(name), name);
  }
  const web = workspaces[0];
  const other = { ...web, dependencies: { ...web.dependencies, commander: '*' } };
  assert.ok(runtimeDependencies(lock, [other], target).some(item => item.name === 'commander'));
  const key = 'node_modules/katex';
  const upgraded = { ...lock, [key]: { ...lock[key], version: '1.0.0' } };
  assert.ok(runtimeDependencies(upgraded, [web], target).some(item => item.name === 'commander'));
});

test('each Mac distribution selects only its own native canvas binary', () => {
  for (const arch of ['arm64', 'x64']) {
    const deps = runtimeDependencies(lock, [lock['packages/sand.canvas']], { platform: 'darwin', arch });
    const binaries = deps.filter(item => item.name.startsWith('@napi-rs/canvas-'));
    assert.deepEqual(binaries.map(item => item.name), ['@napi-rs/canvas-darwin-' + arch]);
  }
});

test('the installed vendors serve dynamic assets and run without development files', t => {
  const directory = mkdtempSync(join(tmpdir(), 'mokrew-vendors-'));
  t.after(() => rmSync(directory, { recursive: true, force: true }));
  const modules = join(directory, 'node_modules');
  for (const { name, from, to } of runtimeDependencies(lock, workspaces, target)) {
    if (name === 'node-pty') continue; // Platform-specific native staging is separate.
    const source = join(root, from);
    const dest = join(directory, to);
    const manifest = read(join(source, 'package.json'));
    copyVendorFiles(source, dest, manifest);
    writeRuntimeManifest(dest, manifest);
    const installed = read(join(dest, 'package.json'));
    assert.equal(installed.devDependencies, undefined);
    assert.deepEqual(read(join(source, 'package.json')), manifest);
  }
  for (const file of [
    'monaco-editor/min/vs/loader.js', 'monaco-editor/min/vs/base/worker/workerMain.js',
    'monaco-editor/min/vs/editor/editor.main.js', 'monaco-editor/min/vs/language/json/jsonWorker.js',
    'monaco-editor/LICENSE', 'monaco-editor/ThirdPartyNotices.txt', 'lucide-static/icons/search.svg',
    'katex/dist/katex.min.css', 'katex/dist/fonts/KaTeX_Main-Regular.woff2', 'dompurify/dist/purify.min.js',
    '@xterm/xterm/lib/xterm.js', '@xterm/xterm/css/xterm.css', '@xterm/addon-fit/lib/addon-fit.js',
  ]) assert.ok(existsSync(join(modules, file)), file);
  for (const file of [
    'monaco-editor/dev', 'monaco-editor/esm', 'monaco-editor/min-maps', 'lucide-static/dist', 'lucide-static/font',
    'katex/cli.js', 'dompurify/dist/purify.cjs.js', '@xterm/xterm/src', 'zod/src', 'zod/index.d.cts',
    'ajv/lib', 'ajv/dist/standalone', 'ajv/dist/ajv.d.ts', 'ajv/dist/ajv.js.map',
  ]) assert.ok(!existsSync(join(modules, file)), file);
  const load = createRequire(join(directory, 'check.cjs'));
  assert.equal(load('katex/package.json').bin, undefined);
  assert.equal(load('katex/package.json').dependencies, undefined);
  assert.equal(read(join(modules, 'dompurify/package.json')).optionalDependencies, undefined);
  for (const entry of ['ajv', 'ajv/dist/2020.js']) {
    const check = new (load(entry))().compile({ type: 'integer' });
    assert.ok(check(42) && !check('42'));
  }
  assert.ok(load('zod').string().safeParse('text').success);
  assert.match(load('katex').renderToString('x^2'), /katex-mathml/u);
  assert.equal(load('bidi-js')().getEmbeddingLevels('العربية').levels[0], 1);
  const cfb = load('cfb');
  const file = cfb.utils.cfb_new();
  cfb.utils.cfb_add(file, 'data', Buffer.from('attachment'));
  const bytes = cfb.write(file, { type: 'buffer', fileType: 'zip', compression: true });
  assert.equal(Buffer.from(cfb.find(cfb.read(bytes, { type: 'buffer' }), 'data').content).toString(), 'attachment');
});
