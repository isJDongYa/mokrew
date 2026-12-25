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
import { copyFileSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, join } from 'node:path';
import { test } from 'node:test';
import { desktopOnboarding } from '../dist/tree/node_modules/@mokrew/growth.desktop/dist/onboarding.js';
import { stageLocalLaunchers } from '../scripts/local-launchers.mjs';

function profile(t) {
  const folder = mkdtempSync(join(tmpdir(), 'mokrew-setup-'));
  t.after(() => rmSync(folder, { recursive: true, force: true, maxRetries: 5 }));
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

test('Windows executes all three launch scripts with Unicode paths and forwards explicit overrides',
  { skip: process.platform !== 'win32' }, t => {
    const directory = join(profile(t), '测试 Windows');
    const bundle = 'mokrew-win32-x64';
    mkdirSync(join(directory, bundle), { recursive: true });
    // Observe exactly what CMD passes to the executable, without opening a GUI.
    copyFileSync(process.execPath, join(directory, bundle, 'mokrew.exe'));
    writeFileSync(join(directory, 'probe.cjs'), [
      'const { MOKREW_ONBOARDING, MOKREW_DATA_DIR, MOKREW_DEFAULT_WORKSPACE_DIR, ELECTRON_RUN_AS_NODE } = process.env;',
      'console.log(JSON.stringify([MOKREW_ONBOARDING, MOKREW_DATA_DIR, MOKREW_DEFAULT_WORKSPACE_DIR, ELECTRON_RUN_AS_NODE, process.argv[2]]));',
    ].join('\n'));
    const env = { ...process.env, USERPROFILE: directory, ELECTRON_RUN_AS_NODE: '1' };
    for (const key of ['MOKREW_ONBOARDING', 'MOKREW_DATA_DIR', 'MOKREW_DEFAULT_WORKSPACE_DIR', 'MOKREW_LAUNCH_CLI']) delete env[key];
    const launch = (file, overrides = {}) => JSON.parse(execFileSync(join(process.env.SystemRoot, 'System32', 'cmd.exe'),
      ['/d', '/v:off', '/c', basename(file), 'probe.cjs', '"space argument"'],
      { cwd: directory, env: { ...env, ...overrides }, encoding: 'utf8', windowsVerbatimArguments: true, timeout: 15_000 }));
    for (const [index, file] of stageLocalLaunchers(directory, bundle, 'win32').entries()) {
      assert.deepEqual(launch(file), [['auto', '0', '1'][index], index ? join(directory, '.mokrew-dev') : null,
        index ? join(directory, 'Documents', 'mokrew-dev') : null, null, 'space argument']);
      const override = index === 2 ? '0' : '1';
      assert.deepEqual(launch(file, { MOKREW_ONBOARDING: override, MOKREW_DATA_DIR: directory,
        MOKREW_DEFAULT_WORKSPACE_DIR: directory }), [override, directory, directory, null, 'space argument']);
    }
  });
