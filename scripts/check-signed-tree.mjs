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
// Verify a real signature change in a throwaway copy, never the developer's installation.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { appendFileSync, constants, cpSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { refreshSignedTree } from './signed-tree.mjs';

assert.equal(process.platform, 'darwin');
const source = resolve(process.argv[2] ?? 'dist/tree');
const { installation } = await import(pathToFileURL(join(source, 'node_modules/@mokrew/tree/dist/installation.js')));
const copy = mkdtempSync(join(tmpdir(), 'mokrew-signed-'));
const readLock = path => JSON.parse(readFileSync(join(path, 'tree-lock.json'), 'utf8'));
const stamp = path => readFileSync(join(path, 'tree-lock.sha256'), 'utf8').trim();
const helper = 'node_modules/@mokrew/growth.desktop/dist/print-slides-macos';
const script = 'node_modules/@mokrew/growth.desktop/dist/desktop.js';
const before = stamp(source);
try {
  installation(source);
  cpSync(source, copy, { recursive: true, mode: constants.COPYFILE_FICLONE });
  const built = readLock(copy);
  assert.ok(built.materials[helper] && built.materials[script]);
  execFileSync('/usr/bin/codesign', ['--force', '--sign', '-', '--identifier', 'app.mokrew.test.print', join(copy, helper)]);
  assert.throws(() => installation(copy), /发行材料摘要不符.*print-slides-macos/u);
  const initial = readFileSync(join(copy, script));
  appendFileSync(join(copy, script), '\n// unexpected edit during signing\n');
  assert.throws(() => refreshSignedTree(copy, built), /非原生材料.*desktop.js/u);
  assert.equal(stamp(copy), before);
  assert.deepEqual(readLock(copy), built);
  writeFileSync(join(copy, script), initial);
  refreshSignedTree(copy, built);
  installation(copy);
  const signed = readLock(copy);
  const after = stamp(copy);
  assert.notEqual(before, after);
  const materials = Object.keys(built.materials).filter(file => signed.materials[file] !== built.materials[file]);
  const packages = Object.keys(built.packages).filter(pkg => signed.packages[pkg].evidence !== built.packages[pkg].evidence);
  assert.deepEqual(materials, [helper]);
  assert.deepEqual(packages, ['@mokrew/growth.desktop']);
  refreshSignedTree(copy, signed);
  assert.equal(stamp(copy), after);
  assert.equal(stamp(source), before);
  assert.deepEqual(readLock(source), built);
  console.log(JSON.stringify({ before, after, materials, packages, staleRejected: true, unrelatedEditRejected: true }));
} finally {
  rmSync(copy, { recursive: true, force: true });
}
