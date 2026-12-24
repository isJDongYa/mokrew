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
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { test } from 'node:test';
import { desktopOnboarding } from '../dist/tree/node_modules/@mokrew/growth.desktop/dist/onboarding.js';
import { stageLocalLaunchers } from '../scripts/local-launchers.mjs';

function profile(t) {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-setup-'));
  t.after(() => rmSync(folder, { recursive: true, force: true }));
  return folder;
}

test('desktop setup survives closing early and remembers completion across restarts', t => {
  const directory = profile(t);
  assert.equal(desktopOnboarding(directory, '0').show, false);
  writeFileSync(join(directory, 'Preferences'), '{}');
  assert.equal(desktopOnboarding(directory).show, true);
  const resumed = desktopOnboarding(directory, 'auto');
  assert.equal(resumed.show, true);
  resumed.complete();
  assert.equal(resumed.show, false);
  assert.equal(desktopOnboarding(directory).show, false);
  const forced = desktopOnboarding(directory, '1');
  assert.equal(forced.show, true);
  forced.complete();
  assert.equal(forced.show, false);
  assert.equal(desktopOnboarding(directory, '1').show, true);
  assert.equal(desktopOnboarding(directory, 'auto').show, false);
  assert.equal(desktopOnboarding(profile(t)).show, true);
});

test('upgrading an existing desktop profile does not introduce an automatic wizard', t => {
  const directory = profile(t);
  mkdirSync(join(directory, 'Local Storage'));
  assert.equal(desktopOnboarding(directory).show, false);
  assert.equal(desktopOnboarding(directory, '1').show, true);
  assert.equal(desktopOnboarding(directory).show, false);
});

test('Windows launchers allow overriding each default and share dev paths', t => {
  const scripts = stageLocalLaunchers(profile(t), 'mokrew-win32-x64', 'win32');
  assert.deepEqual(scripts.map(file => basename(file)), ['start-mokrew.cmd', 'start-mokrew-dev.cmd', 'start-mokrew-dev-onboarding.cmd']);
  scripts.forEach((file, index) => {
    const script = readFileSync(file, 'utf8');
    assert.ok(script.includes('if not defined MOKREW_ONBOARDING set "MOKREW_ONBOARDING=' + ['auto', '0', '1'][index] + '"'));
    assert.equal(script.includes('MOKREW_DATA_DIR=%USERPROFILE%\\.mokrew-dev'), index > 0);
    assert.equal(script.includes('MOKREW_DEFAULT_WORKSPACE_DIR=%USERPROFILE%\\Documents\\mokrew-dev'), index > 0);
  });
});
