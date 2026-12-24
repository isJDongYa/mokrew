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
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, relative } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';

test('document checks use the requested installation even when a local build exists', t => {
  const cwd = mkdtempSync(join(tmpdir(), 'document-check-'));
  t.after(() => rmSync(cwd, { recursive:true, force:true }));
  const target = join(cwd, 'installed 包 #1');
  for (const [path, value] of [[join(cwd, 'dist/tree'), 'local'], [target, 'selected']]) {
    const pkg = join(path, 'node_modules/@mokrew/fixture');
    mkdirSync(pkg, { recursive:true });
    writeFileSync(join(path, 'tree-lock.sha256'), value + '\n');
    writeFileSync(join(path, 'tree-lock.json'), JSON.stringify({value}));
    writeFileSync(join(pkg, 'entry.mjs'), 'export default ' + JSON.stringify(value));
    if (value === 'local') writeFileSync(join(pkg, 'not-installed.mjs'), 'export default false');
  }
  const script = new URL('../scripts/document-check.mjs', import.meta.url).href;
  const source = [
    "import assert from 'node:assert/strict'",
    "import { readFileSync } from 'node:fs'",
    'import { installed, treeLock, buildId } from ' + JSON.stringify(script),
    "assert.equal(buildId(), 'selected')",
    "assert.equal(JSON.parse(readFileSync(treeLock)).value, 'selected')",
    "assert.equal((await installed('fixture/entry.mjs')).default, 'selected')",
    "await assert.rejects(installed('fixture/not-installed.mjs'), {code:'ERR_MODULE_NOT_FOUND'})",
  ].join('\n');
  execFileSync(process.execPath, ['--input-type=module', '--eval', source], {
    cwd, env:{...process.env, MOKREW_DOCUMENT_TREE:target},
  });
});

test('checks and their fixture helpers cannot hard-code a second set of document packages or a build digest', () => {
  const root = fileURLToPath(new URL('../scripts/', import.meta.url));
  const violations = [];
  for (const item of readdirSync(root, {recursive:true, withFileTypes:true})) {
    if (!item.isFile() || !item.name.endsWith('.mjs')) continue;
    const filename = join(item.parentPath,item.name);
    const path = relative(root, filename).replaceAll('\\','/');
    if (!/^(?:(?:check|run|audit)-)?(?:documents?|docx|pptx|xlsx|pdf)(?:[-./])/u.test(path)) continue;
    if (/dist\/tree\/(?:node_modules\/@mokrew\/|tree-lock\.)/u.test(readFileSync(filename,'utf8'))) violations.push(path);
  }
  assert.deepEqual(violations, []);
});

test('spreadsheet parsing, editing and projection respect AST and package boundaries', () => {
  execFileSync(process.execPath, [fileURLToPath(new URL('../scripts/check-xlsx-layer-dependencies.mjs', import.meta.url))]);
});

test('downloads are read only after the complete ZIP ending and its comment arrive', async t => {
  const { downloadedZip } = await import('../scripts/document-check.mjs');
  const { zipSync } = await import('fflate');
  const folder = mkdtempSync(join(tmpdir(), 'document-download-'));
  t.after(() => rmSync(folder, { recursive:true, force:true }));
  const file = join(folder, 'copy.xlsx');
  const bytes = Buffer.from(zipSync({ 'part.xml':Buffer.from('<sheet/>') }));
  assert.equal(downloadedZip(file), undefined);
  for (const cut of [0, bytes.length - 22, bytes.length - 1]) {
    writeFileSync(file, bytes.subarray(0, cut));
    assert.equal(downloadedZip(file), undefined);
  }
  writeFileSync(file, bytes);
  assert.deepEqual(downloadedZip(file), bytes);
  bytes.writeUInt16LE(3, bytes.length - 2);
  writeFileSync(file, bytes);
  assert.equal(downloadedZip(file), undefined);
  const commented = Buffer.concat([bytes, Buffer.from('END')]);
  writeFileSync(file, commented);
  assert.deepEqual(downloadedZip(file), commented);
});

test('suite records the original sample digest and rejects changed input', async t => {
  const { documentSamples } = await import('../scripts/document-check.mjs');
  const root = mkdtempSync(join(tmpdir(), 'document-samples-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));
  for (const key of ['MOKREW_TEST1_DIR', 'MOKREW_CHECKLIST_SAVED']) {
    const previous = process.env[key];
    t.after(() => {
      if (previous === undefined) delete process.env[key];
      else process.env[key] = previous;
    });
    process.env[key] = root;
  }
  const { fixtures, output, sample } = documentSamples('pptx', 'roundtrip');
  mkdirSync(fixtures, { recursive: true });
  const input = join(fixtures, 'deck.pptx');
  const records = join(output, 'input-hashes.json');
  writeFileSync(input, 'abc');
  assert.equal(sample('deck.pptx').toString(), 'abc');
  const saved = readFileSync(records, 'utf8');
  assert.deepEqual(JSON.parse(saved), {
    'deck.pptx': 'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad'
  });
  writeFileSync(input, 'changed');
  assert.throws(() => sample('deck.pptx'), /Fixture changed/);
  assert.equal(readFileSync(records, 'utf8'), saved);
});


test('invalid isolated desktop runs fail before opening the host', () => {
  const runner = fileURLToPath(new URL('../scripts/check-desktop.mjs', import.meta.url));
  const env = { ...process.env, MOKREW_DOCX_SCENARIO_ONLY: '1' };
  for (const format of ['XLSX', 'PPTX', 'PDF']) delete env['MOKREW_' + format + '_SCENARIO_ONLY'];
  for (const [variables, message] of [
    [{ MOKREW_DOCX_SCENARIO: '' }, 'Missing DOCX desktop scenario'],
    [{ MOKREW_DOCX_SCENARIO: 'session417', MOKREW_DOCUMENT_CHECKLIST: '0' }, 'Unknown DOCX desktop batch for session417 (0)'],
    [{ MOKREW_PPTX_SCENARIO_ONLY: '1' }, 'Choose one format'],
  ]) {
    const result = spawnSync(process.execPath, [runner], { env: { ...env, ...variables }, encoding: 'utf8' });
    assert.equal(result.status, 1, result.stderr);
    assert.ok(result.stderr.includes(message), result.stderr);
  }
});
