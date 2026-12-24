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
import { spawnSync } from 'node:child_process';
import { existsSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { docxDesktopPlan, docxDesktopRoutes, nativeMenus } from '../scripts/docx-desktop-scenarios.mjs';
import { docxRunCompleted, docxSuites } from '../scripts/docx-suites.mjs';

test('DOCX desktop defaults preserve their order and resolve to actual tests', () => {
  const plan = docxDesktopPlan([], {});
  assert.equal(plan.length, 809);
  assert.deepEqual(plan.slice(0, 3).map(e => e.name), ['coreRoundtrip', 'coreHistory', 'coreComposition']);
  assert.equal(plan.at(-1).name, 'paperFormGuard');
  for (const { batch, name } of plan) {
    const [[script, fixtures, check]] = docxDesktopRoutes(batch, name, true, {});
    assert.ok(existsSync(new URL('../scripts/' + script, import.meta.url)), script);
    assert.ok(fixtures && check);
  }
  assert.ok(!plan.some(e => e.name === 'storyDirection' || e.name === 'session417'));
});

test('DOCX named runs resolve dynamic cases and keep batch and isolation boundaries', () => {
  const names = ['storyDirection', '38.storyDirection', 'outputControls', 'packageMacroName',
    'reflow417', 'session417', 'paperBase', 'paperNote', 'paperWidth', 'dualViewRuns'];
  const plan = docxDesktopPlan(names, {});
  assert.deepEqual(plan.map(e => e.batch + '.' + e.name), [
    '38.storyDirection', '38.outputControls', '37.packageMacroName', '42.reflow417',
    '46.session417', '46.paperBase', '46.paperNote', '46.paperWidth', '46.dualViewRuns',
  ]);
  assert.deepEqual(docxDesktopRoutes('38', 'storyDirection', true, {}),
    [['./check-docx-story-flow-desktop.mjs', 'files', 'direction']]);
  const batch = docxDesktopRoutes('46', undefined, false, {});
  assert.ok(batch.length > 0);
  assert.ok(!batch.some(([, , check]) => check === 'checkPaperCauses'));
  assert.deepEqual(docxDesktopRoutes('36', undefined, false, {}), []);
  assert.throws(() => docxDesktopRoutes('38', 'ribbonGridMixed', false, {}), /Unknown DOCX/);
  for (const { batch, name } of docxDesktopPlan([...nativeMenus, 'ribbonGridMixed'], {})) {
    assert.equal(batch, ['nativeWordMenu', 'nativeWordLifecycle', 'nativeWordFiles', 'nativeWordCreate'].includes(name) ? '42' : '38');
    assert.equal(docxDesktopRoutes(batch, name, true, {}).length, 1);
  }
});

test('DOCX empty, unknown, ambiguous and unavailable desktop requests fail closed', () => {
  for (const name of ['', 'toString', '__proto__', '37.storyDirection', '37.', '38.storyDirection.extra', 'notACase']) {
    assert.throws(() => docxDesktopPlan([name], {}), /Unknown DOCX desktop scenario/);
  }
  assert.throws(() => docxDesktopRoutes('46', ' ', true, {}), /Missing DOCX/);
  assert.throws(() => docxDesktopRoutes('constructor', 'session417', true, {}), /Unknown DOCX desktop batch/);
  assert.throws(() => docxDesktopRoutes('38', 'session417', true, {}), /Unknown DOCX desktop scenario/);
  for (const name of ['localWriting', 'versions', 'inspection']) {
    assert.throws(() => docxDesktopPlan([name], {}), /Ambiguous DOCX/);
  }
  const qualified = docxDesktopPlan(['38.localWriting', '42.localWriting'], {});
  assert.deepEqual(qualified.map(e => e.key), ['38.localWriting', '42.localWriting']);
  assert.deepEqual(qualified.map(e => docxDesktopRoutes(e.batch, e.name, true, {})[0][2]),
    ['checkDocxLocalWriting', 'checkLocalWriting']);
  for (const [name, key] of [['devicePrint', 'MOKREW_TEST_PRINTER'], ['voiceOver', 'MOKREW_VOICEOVER_SIGNAL_DIR'],
    ['42.coreMacIme', 'MOKREW_DOCX_MACOS_IME_HELPER']]) {
    assert.throws(() => docxDesktopPlan([name], {}), /Unknown DOCX|requires/);
    assert.equal(docxDesktopPlan([name], { [key]: 'set' }).length, 1);
  }
});

test('DOCX helpers cannot become tests and a successful process alone is insufficient', t => {
  const suites = docxSuites();
  for (const name of ['compile-inputs', 'chart-user-shapes']) assert.equal(suites.has(name), false);
  for (const name of ['compile-fidelity', 'chart-table', 'chart-options', 'chart-extensions']) assert.ok(suites.has(name));
  const dir = mkdtempSync(join(tmpdir(), 'docx-check-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  assert.equal(docxRunCompleted('', undefined, dir), false);
  writeFileSync(join(dir, 'results.json'), '{"checks":1}');
  assert.equal(docxRunCompleted('', undefined, dir), true);
  for (const empty of ['ℹ tests 0\n', 'ℹ tests 2\nℹ pass 0\n', 'TAP version 13\n1..0\n# tests 0\n']) {
    assert.equal(docxRunCompleted(empty, undefined, dir), false);
  }
  assert.equal(docxRunCompleted('ℹ tests 1\nℹ pass 1\n', undefined, dir), true);
  const target = { batch: '46', name: 'session417' };
  assert.equal(docxRunCompleted('Opened file tree\n', target, dir), false);
  assert.equal(docxRunCompleted('DOCX desktop complete 38.session417\n', target, dir), false);
  assert.equal(docxRunCompleted('DOCX desktop complete 46.session417\n', target, dir), true);
});

test('DOCX CLI help and invalid names require neither a desktop nor a build', () => {
  const env = { ...process.env };
  delete env.MOKREW_TEST1_DIR;
  const run = (name, ...args) => spawnSync(process.execPath,
    [fileURLToPath(new URL('../scripts/' + name + '.mjs', import.meta.url)), ...args], { env, encoding: 'utf8' });
  const help = run('run-docx-core', '--help');
  assert.equal(help.status, 0, help.stderr);
  const suites = docxSuites();
  const smoke = help.stdout.match(/No arguments runs smoke: (.+)/u)[1].split(' ');
  assert.equal(smoke.length, 9);
  for (const name of smoke) assert.ok(suites.has(name), name);
  assert.equal(run('run-docx-core', 'desktop', '--help').status, 0);
  assert.equal(run('check-desktop', '--help').status, 0);
  for (const [profile, name, message] of [['desktop', '38.session417', /Unknown DOCX desktop scenario/],
    ['ranges', 'localWriting', /Ambiguous DOCX/], ['replay', 'compile-inputs', /Unknown DOCX suite/]]) {
    const result = run('run-docx-core', profile, name);
    assert.equal(result.status, 1);
    assert.match(result.stderr, message);
  }
});
