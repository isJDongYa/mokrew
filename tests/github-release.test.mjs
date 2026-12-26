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
import { createHash } from 'node:crypto';
import { mkdtemp, mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { basename, join } from 'node:path';
import { tmpdir } from 'node:os';
import { test } from 'node:test';
import { planRelease, prepareArchive, prepareFiles, publishRelease, releaseNames, updateDevelopment } from '../scripts/github-release.mjs';

const commit = 'b'.repeat(40);
const installers = ['macos-arm64.dmg', 'macos-x64.dmg', 'windows-x64-setup.exe', 'linux-x64.deb', 'linux-arm64.deb']
  .map(suffix => 'mokrew-0.1.0-' + suffix);
const reports = ['darwin-arm64', 'darwin-x64', 'win32-x64', 'linux-x64', 'linux-arm64'].flatMap(target =>
  ['third-party-notices.zip', 'sbom.cdx.json', 'audit.txt'].map(suffix => `mokrew-0.1.0-${target}-full-${suffix}`));
const source = 'mokrew-v0.1.0-source.zip';
const env = { RELEASE_ACTION: 'release', RELEASE_TARGET: 'v0.1.0', GITHUB_SHA: commit,
  GITHUB_REF_NAME: 'main', GITHUB_RUN_ID: '20' };
const fixed = { tag_name: 'v0.1.0', draft: false, prerelease: false,
  assets: [...installers, 'SHA256SUMS'].map(name => ({ name, state: 'uploaded', size: 2 })) };
const api = {
  get: path => path.startsWith('releases/tags/') ? fixed : { sha: commit },
  list: () => [],
  content: (_, path) => path === 'package.json' ? '{"version":"0.1.0"}' : '# Mokrew 0.1.0\n\nSummary.\n\n## Details',
};

async function fixture(t) {
  const dir = await mkdtemp(join(tmpdir(), 'mokrew-release-fixture-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  for (const name of ['installers', 'compliance']) await mkdir(join(dir, name));
  for (const name of installers) await writeFile(join(dir, 'installers', name), name);
  for (const name of reports) await writeFile(join(dir, 'compliance', name), name);
  await writeFile(join(dir, source), source);
  return dir;
}

test('release checksums cover only the five installers and the Actions archive has its own checksums', async t => {
  const dir = await fixture(t);
  await writeFile(join(dir, 'installers', 'debug.exe'), 'extra');
  assert.deepEqual(releaseNames('0.1.0'), installers);
  const archive = await prepareArchive(dir, '0.1.0');
  const published = await prepareFiles(dir, '0.1.0');
  for (const [folder, files, names] of [['archive', archive, [...reports, source]], ['publish', published, installers]]) {
    const expected = [...names, 'SHA256SUMS'];
    assert.deepEqual(files.map(item => basename(item.file)), expected);
    assert.deepEqual((await readdir(join(dir, folder))).sort(), expected.sort());
    const sums = names.map(name => createHash('sha256').update(name).digest('hex') + '  ' + name + '\n').join('');
    assert.equal(await readFile(join(dir, folder, 'SHA256SUMS'), 'utf8'), sums);
  }
});

test('an incomplete archive or installer set fails before publication', async t => {
  const dir = await fixture(t);
  await rm(join(dir, 'compliance', reports[0]));
  await assert.rejects(prepareArchive(dir, '0.1.0'), /ENOENT/);
  await writeFile(join(dir, 'installers', installers[0]), '');
  await assert.rejects(prepareFiles(dir, '0.1.0'), /Empty asset/);
});

test('manual release selects the five native targets and retries only incomplete jobs', () => {
  const plan = planRelease(env, api);
  assert.deepEqual(plan.targets.map(item => item.target), ['darwin-arm64', 'darwin-x64', 'win32-x64', 'linux-x64', 'linux-arm64']);
  const artifacts = plan.targets.slice(1).map(({ target }) => ({
    name: `mokrew-v0.1.0-${commit}-${target}`, workflow_run: { head_branch: 'main', id: 20 },
  }));
  const remote = { ...api, list: path => path.startsWith('actions/') ? [{ artifacts }] : [] };
  assert.deepEqual(planRelease(env, remote).targets, plan.targets.slice(0, 1));
  assert.throws(() => planRelease({ ...env, GITHUB_RUN_ID: '21' }, remote), /rerun 20 --failed/);
  assert.throws(() => planRelease(env, { ...api, list: () => [fixed] }), /already exists/);
  for (const target of ['dev', 'v0.1.1', 'main', 'v0.1.0\ncommand', 'v0.1.0-preview']) {
    assert.throws(() => planRelease({ ...env, RELEASE_TARGET: target }, api));
  }
  const dev = { ...env, RELEASE_ACTION: 'development', RELEASE_TARGET: '' };
  assert.equal(planRelease(dev, remote).targets.length, 5);
  assert.equal(planRelease(dev, remote).build, '0.1.0-dev.20.' + commit.slice(0, 12));
  assert.throws(() => planRelease({ ...dev, RELEASE_TARGET: 'main' }, api));
});

test('stable selection builds nothing and accepts only complete published versions', async () => {
  const select = { ...env, RELEASE_ACTION: 'stable' };
  assert.deepEqual(planRelease(select, api).targets, []);
  const legacy = { ...fixed, assets: [...fixed.assets, ...[...reports, source].map(name => ({ name, state: 'uploaded', size: 2 }))] };
  assert.deepEqual(planRelease(select, { ...api, get: path => path.startsWith('releases/') ? legacy : { sha: commit } }).targets, []);
  for (const override of [{ prerelease: true }, { draft: true }, { assets: fixed.assets.slice(1) }, { assets: fixed.assets.slice(0, -1) }]) {
    assert.throws(() => planRelease(select, { ...api, get: path => path.startsWith('releases/') ? { ...fixed, ...override } : { sha: commit } }));
  }
  const calls = [];
  await publishRelease({ ...select, RELEASE_TAG: fixed.tag_name, RELEASE_VERSION: '0.1.0', RELEASE_COMMIT: commit },
    { ...api, release: (...args) => calls.push(args) });
  assert.deepEqual(calls, [['edit', 'v0.1.0', '--latest', '--verify-tag']]);
});

test('development updates the same pre-release only after every uploaded asset matches its digest', async t => {
  const dir = await fixture(t);
  const build = '0.1.0-dev.20.' + commit.slice(0, 12);
  const archive = await prepareArchive(dir, '0.1.0', build);
  assert.equal(basename(archive.at(-2).file), 'mokrew-v' + build + '-source.zip');
  const files = await prepareFiles(dir, '0.1.0', build);
  const names = installers.map(name => name.replace('0.1.0', build));
  assert.deepEqual(files.map(item => basename(item.file)), [...names, 'SHA256SUMS-' + build]);
  const sums = await readFile(files.at(-1).file, 'utf8');
  assert.deepEqual(sums.trim().split('\n').map(line => line.slice(66)), names);
  const prior = { id: 17, tag_name: 'dev', prerelease: true };
  const old = { id: 3, name: 'SHA256SUMS-0.1.0-dev.19.aaaaaaaaaaaa' };
  const assets = [old, { id: 4, name: 'mokrew-v0.1.0-dev.19.aaaaaaaaaaaa-source.zip' },
    { id: 5, name: 'mokrew-0.1.0-dev.19.aaaaaaaaaaaa-darwin-arm64-full-audit.txt' }, { id: 6, name: 'unrelated.txt' }];
  const events = [];
  const remote = {
    list: path => path.startsWith('releases/17/assets') ? assets : [prior],
    get: () => ({ sha: 'a'.repeat(40) }),
    release: (...args) => events.push(args),
    moveDev: sha => events.push(['move', sha]),
    remove: id => events.push(['remove', id]),
  };
  const run = () => updateDevelopment(remote, files, build, commit, '2026-01-01T00:00:00Z');
  assert.throws(run, /Unverified/);
  assert.deepEqual(events.map(([action]) => action), ['upload']);
  assets.push(...files.map(item => ({ name: basename(item.file),
    size: item.size, digest: 'sha256:' + item.digest, state: 'uploaded' })));
  remote.release = () => { throw new Error('offline'); };
  assert.throws(run, /offline/);
  assert.deepEqual(events.slice(-2), [['move', commit], ['move', 'a'.repeat(40)]]);
  remote.release = (...args) => events.push(args);
  run();
  assert.deepEqual(events.slice(-5).map(([action]) => action), ['move', 'edit', 'remove', 'remove', 'remove']);
  const edit = events.at(-4);
  assert.ok(edit.includes('--prerelease'));
  assert.ok(edit.includes('--latest=false'));
  assert.ok(edit.join(' ').includes('/guide/latest?lang=zh-CN'));
  assert.deepEqual(events.slice(-3), [['remove', 3], ['remove', 4], ['remove', 5]]);
  prior.body = '<!-- mokrew-dev 0.1.0-dev.21.aaaaaaaaaaaa ' + commit + ' 2026-01-02T00:00:00Z -->';
  assert.throws(run, /newer development run/);
});
