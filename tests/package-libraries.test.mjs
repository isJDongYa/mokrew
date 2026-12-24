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
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { workspacePackages } from '../scripts/workspace-packages.mjs';

function project(t) {
  const root = mkdtempSync(join(tmpdir(), 'mokrew-packages-'));
  t.after(() => rmSync(root, { recursive:true, force:true }));
  const put = (path, overrides) => {
    const dir = join(root, path);
    mkdirSync(dir, {recursive:true});
    const name = '@mokrew/' + path.split('/').at(-1);
    writeFileSync(join(dir, 'package.json'), JSON.stringify({name, ...overrides}));
    return dir;
  };
  const dependency = {dependencies:{'@mokrew/pages':'1.0.0'}};
  const library = (overrides = {}) => put('word/libraries/pages', {private:true,
    mokrew:{ linkedExports:true }, exports:{'./flow':{default:'./dist/flow.js'}}, ...overrides});
  put('word', dependency);
  library();
  return { root, library, put, dependency };
}

test('format libraries have a single owner and cannot be imported by another package', t => {
  const {root, put, dependency} = project(t);
  assert.equal(workspacePackages(root).get('@mokrew/pages').owner, '@mokrew/word');
  put('slides', dependency);
  assert.throws(() => workspacePackages(root), /只能由所属包/u);
  put('slides', {});
  put('word', {});
  assert.throws(() => workspacePackages(root), /必须由所属包引用/u);
});

test('format libraries have no executable, standalone entry or Growth registration', t => {
  const {root, library} = project(t);
  for (const fields of [{ private:false }, { main:'entry.js' }, { bin:'command.js' },
    { exports:{'.':{default:'./dist/entry.js'}} }, { mokrew:{linkedExports:true, processEntries:['worker']} }]) {
    library(fields);
    assert.throws(() => workspacePackages(root), /不得声明运行入口/u);
  }
  writeFileSync(join(library(), 'growth.json'), '{}');
  assert.throws(() => workspacePackages(root), /不得声明运行入口/u);
});

test('an owner cannot shadow a workspace package with a private library', t => {
  const {root, put} = project(t);
  put('pages', {});
  assert.throws(() => workspacePackages(root), /重复/u);
});
