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
import { mkdtemp, mkdir, readFile, readdir, rename, rm, writeFile } from 'node:fs/promises';
import { basename, join } from 'node:path';
import { tmpdir } from 'node:os';
import { test } from 'node:test';
import { planRelease, prepareArchive, prepareFiles, publishRelease, releaseNames, updateDevelopment, updatedRegistry, publishSeries, releaseArticle } from '../scripts/github-release.mjs';

const commit = 'b'.repeat(40);
const installers = ['macos-arm64.dmg', 'macos-x64.dmg', 'windows-x64-setup.exe', 'linux-x64.deb', 'linux-arm64.deb']
  .map(suffix => 'mokrew-0.1.0-' + suffix);
const reports = ['darwin-arm64', 'darwin-x64', 'win32-x64', 'linux-x64', 'linux-arm64'].flatMap(target =>
  ['third-party-notices.zip', 'sbom.cdx.json', 'audit.txt'].map(suffix => `mokrew-0.1.0-${target}-full-${suffix}`));
const source = 'mokrew-v0.1.0-source.zip';
const env = { RELEASE_ACTION: 'series', RELEASE_TARGET: 'v0.1.0', GITHUB_SHA: commit,
  GITHUB_REF_NAME: 'main', GITHUB_RUN_ID: '20' };
const state = { stable: '0.1', dev: null, series: { '0.1': { current: '0.1.0' } } };
const marker = (version, sha) => '<!-- mokrew-series ' + version + ' ' + sha + ' 2026-12-25T09:22:57Z ' + sha + ' -->';
const fixed = { id: 10, tag_name: 'v0.1', body: marker('0.1.0',commit), draft: false, prerelease: false,
  assets: [...installers, 'SHA256SUMS'].map(name => ({ name, state: 'uploaded', size: 2 })) };
const api = {
  get: path => path.startsWith('releases/') ? fixed : path.startsWith('contents/') ?
    { content: Buffer.from(JSON.stringify(state)).toString('base64') } : { sha: commit },
  list: () => [],
  content: (_, path) => path === 'package.json' ? '{"version":"0.1.0"}' : '# Mokrew 0.1\n\nSummary.\n\n## ' +
    (path.includes('/en/') ? 'Release history' : '更新记录') + '\n\n### 0.1.0 · 2026-12-25\n\n- Initial.',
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
  assert.throws(() => planRelease(env, { ...api, list: path => path.startsWith('actions/') ? [] : [fixed] }), /already exists/);
  for (const target of ['dev', 'v0.1.1', 'main', 'v0.1.0\ncommand', 'v0.1.0-preview']) {
    assert.throws(() => planRelease({ ...env, RELEASE_TARGET: target }, api));
  }
  const dev = { ...env, RELEASE_ACTION: 'dev', RELEASE_TARGET: '' };
  assert.equal(planRelease(dev, remote).targets.length, 5);
  assert.equal(planRelease(dev, remote).build, '0.1.0-dev.20.' + commit.slice(0, 12));
  assert.throws(() => planRelease({ ...dev, RELEASE_TARGET: 'main' }, api));
});

test('stable selection builds nothing and accepts only complete published versions', async () => {
  const select = { ...env, RELEASE_ACTION: 'stable', RELEASE_TARGET: 'v0.1' };
  assert.deepEqual(planRelease(select, api).targets, []);
  const legacy = { ...fixed, assets: [...fixed.assets, ...[...reports, source].map(name => ({ name, state: 'uploaded', size: 2 }))] };
  assert.deepEqual(planRelease(select, { ...api, get: path => path.startsWith('releases/') ? legacy : { sha: commit } }).targets, []);
  for (const override of [{ prerelease: true }, { draft: true }, { assets: fixed.assets.slice(1) }, { assets: fixed.assets.slice(0, -1) }]) {
    assert.throws(() => planRelease(select, { ...api, get: path => path.startsWith('releases/') ? { ...fixed, ...override } : { sha: commit } }));
  }
  const calls = [];
  await publishRelease({ ...select, RELEASE_TAG: fixed.tag_name, RELEASE_VERSION: '0.1.0', RELEASE_COMMIT: commit },
    { ...api, release: (...args) => calls.push(args) });
  assert.deepEqual(calls, [['edit', 'v0.1', '--latest', '--verify-tag']]);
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
  assert.ok(edit.join(' ').includes('/guide/dev?lang=zh-CN'));
  assert.deepEqual(events.slice(-3), [['remove', 3], ['remove', 4], ['remove', 5]]);
  prior.body = '<!-- mokrew-dev 0.1.0-dev.21.aaaaaaaaaaaa ' + commit + ' 2026-01-02T00:00:00Z -->';
  assert.throws(run, /newer development run/);
});

test('series history is strictly descending, within one series and starts with the selected patch', () => {
  const body = api.content(commit, 'docs/0.1/en/release.md');
  const next = body.replace('### 0.1.0', '### 0.1.10 · 2026-12-27\n\n- Fix\n\n### 0.1.0');
  assert.equal(releaseArticle(next,'0.1.10','en').history, '0.1.10@2026-12-27,0.1.0@2026-12-25');
  for (const bad of ['0.2.0','0.1.10','0.1.12','0.1.2']) {
    assert.throws(() => releaseArticle(next.replace('### 0.1.0','### ' + bad),'0.1.10','en'));
  }
  assert.throws(() => releaseArticle(next.replace('Fix','TODO'),'0.1.10','en'));
});

test('a new patch must keep the previous published entries and dates', () => {
  const prior = { ...fixed, body: '### 0.1.1 · 2026-12-26\n\n' + marker('0.1.1', commit),
    assets: fixed.assets.map(asset => ({ ...asset, name:asset.name.replace('0.1.0','0.1.1') })) };
  const patch = { ...env, RELEASE_ACTION:'patch', RELEASE_TARGET:'v0.1.2' };
  const remote = entry => ({
    get: path => path.startsWith('releases/') ? prior : { sha:commit },
    list: path => path.startsWith('releases') ? [prior] : [],
    content: (sha,path) => path === 'package.json' ? '{"version":"0.1.2"}' :
      api.content(sha,path).replace('### 0.1.0', '### 0.1.2 · 2026-12-28\n\n- Fix.\n\n' + entry + '### 0.1.0'),
  });
  assert.throws(() => planRelease(patch, remote('')), /Keep published/);
  assert.throws(() => planRelease(patch, remote('### 0.1.1 · 2026-12-27\n\n- Fix.\n\n')), /Keep published/);
  assert.equal(planRelease(patch, remote('### 0.1.1 · 2026-12-26\n\n- Fix.\n\n')).targets.length,5);
});

test('patches, promotion and dev builds have independent channel pointers', () => {
  const second = updatedRegistry(state,'series','0.2.0');
  assert.equal(second.stable,'0.2');
  const older = updatedRegistry(second,'patch','0.1.10');
  assert.equal(older.series['0.1'].current,'0.1.10');
  assert.equal(older.stable,'0.2');
  assert.throws(() => updatedRegistry(older,'patch','0.1.9'));
  const dev = updatedRegistry(older,'dev','0.2.0','0.2.0-dev.20.bbbbbbbbbbbb');
  assert.deepEqual(updatedRegistry(dev,'stable','0.1.10'), { ...dev, stable:'0.1' });
  assert.equal(state.series['0.1'].current,'0.1.0');
});

test('a series rotates only its own assets, rolls back failed edits and preserves the exact tag', async t => {
  const next = 'c'.repeat(40);
  for (const failure of ['upload', 'edit', null]) {
    const dir = await fixture(t);
    const files = await prepareFiles(dir,'0.1.0','0.1.1');
    const sums = files.at(-1);
    await rename(sums.file,join(dir,'SHA256SUMS'));
    sums.file = join(dir,'SHA256SUMS');
    const prior = structuredClone(fixed);
    prior.assets.forEach((a,i) => a.id=i);
    prior.assets.push({id:9,name:'custom.txt'});
    let head = commit;
    const api = {
      get: path => path.startsWith('releases/') ? prior : { sha: path.endsWith('/v0.1') ? head : path.endsWith('.1.1') ? next : commit },
      list: () => structuredClone(prior.assets),
      release: (verb,tag,...args) => {
        assert.equal(tag, 'v0.1');
        if (verb === 'upload') {
          prior.assets.push(...args.map((file,i) => ({id:10+i,name:basename(file),size:files[i].size,
            state:'uploaded',digest:'sha256:'+(failure==='upload'?'bad':files[i].digest)})));
        } else {
          assert.equal(verb, 'edit');
          assert.ok(args.includes('--latest=false'));
          if (failure) throw Error('offline');
          prior.body = args[args.indexOf('--notes')+1];
        }
      },
      moveSeries: (tag,sha) => { assert.equal(tag,'v0.1'); head=sha; },
      rename: (id,name) => prior.assets.find(item => item.id===id).name=name,
      remove: id => prior.assets=prior.assets.filter(item => item.id!==id),
    };
    const run = publishSeries(api, prior, files, { version:'0.1.1',commit:next,notes:marker('0.1.1',next),stable:false,action:'patch' });
    if (failure) await assert.rejects(run,/Unverified|offline/);
    else await run;
    assert.equal(head,failure ? commit : next);
    assert.equal(prior.assets.find(a=>a.name==='SHA256SUMS').id,failure ? 5 : 15);
    if (!failure) assert.deepEqual(prior.assets.map(a=>a.name).sort(),[...releaseNames('0.1.1'),'SHA256SUMS','custom.txt'].sort());
  }
});
