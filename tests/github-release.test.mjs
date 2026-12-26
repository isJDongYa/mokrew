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
import { mkdtemp, mkdir, rm, writeFile } from 'node:fs/promises';
import { basename, join } from 'node:path';
import { tmpdir } from 'node:os';
import { test } from 'node:test';
import { approval, assembleCandidate, planBuild, readCandidate, releaseArticle, releaseNames, publishRelease, verifyRelease } from '../scripts/github-release.mjs';

const commit = 'b'.repeat(40);
const hash = text => createHash('sha256').update(text).digest('hex');
const version = '0.1.0';
const tag = 'v' + version;
const config = { schema:2, product:'mokrew', version, targets:['mac-arm64','mac-x64','win-x64','linux-x64','linux-arm64'] };
const env = { GITHUB_SHA:commit, GITHUB_RUN_ID:'9554', GITHUB_RUN_NUMBER:'42', RELEASE_TARGET:version };
const plan = planBuild(env,config,{version});

async function fixture(t, corrupt) {
  const dir = await mkdtemp(join(tmpdir(),'mokrew-candidate-'));
  t.after(() => rm(dir,{recursive:true,force:true}));
  for (const name of ['installers','compliance']) await mkdir(join(dir,name));
  await writeFile(join(dir,'mokrew-v0.1.0-source.zip'),'src');
  for (const [i, {target}] of plan.targets.entries()) {
    for (const suffix of ['third-party-notices.zip','sbom.cdx.json','audit.txt']) {
      await writeFile(join(dir,'compliance',`mokrew-0.1.0-${target}-full-${suffix}`),'audit');
    }
    const name = releaseNames(version)[i];
    await writeFile(join(dir,'installers',name),name);
    const proof = { ...plan, target:config.targets[i], signing:i < 2 ? 'adhoc' : 'unsigned', lock:hash('lock'),
      tree:hash(target), license:hash('license'), file:{ name,size:name.length,sha256:hash(name) } };
    if (i === 3 && corrupt) corrupt(proof);
    await writeFile(join(dir,proof.target + '.proof.json'), JSON.stringify(proof));
  }
  const record = await assembleCandidate(dir,plan);
  return { folder:join(dir,'candidate'), record };
}

function dispatch(record, action = 'publish') {
  const command = { publish:'Publish', stable:'Stabilize', withdraw:'Withdraw' }[action];
  return { GITHUB_ACTOR:'maintainer', GITHUB_REPOSITORY_OWNER:'maintainer', RELEASE_ACTION:action, RELEASE_TARGET:record.version,
    RELEASE_RUN:record.run, RELEASE_BUILD:String(record.build), RELEASE_DIGEST:record.sha256,
    RELEASE_CONFIRMATION:command + ' Mokrew ' + record.version, RELEASE_REASON:'Test withdrawal' };
}

const article = lang => '# Mokrew 0.1\n\nSummary\n\n## ' + (lang === 'en' ? 'Release history' : '更新记录') +
  '\n\n### 0.1.0 · 2026-12-26\n\n- Feature\n- Fix\n';

function mock(record) {
  let ref;
  let release;
  const tagId = 'e'.repeat(40);
  const writes = [];
  const api = {
    writes, get release() { return release },
    get(path) {
      if (path === 'commits/refs/tags/' + tag) return { sha: record.commit };
      if (path === 'actions/runs/' + record.run) return { path:'.github/workflows/build.yml',event:'workflow_dispatch',
        head_branch:'main',head_sha:record.commit,run_number:record.build,conclusion:'success',repository:{id:1},head_repository:{id:1} };
      if (path === 'releases/7' || path === 'releases/latest' && !release.prerelease) return structuredClone(release);
      throw Error('Unexpected API read ' + path);
    },
    list(path) {
      if (path.startsWith('git/matching-refs/')) return ref ? [ref] : [];
      if (path.startsWith('releases?')) return release ? [structuredClone(release)] : [];
      throw Error(path);
    },
    content(source,path) {
      assert.equal(source,commit);
      return path === 'package-lock.json' ? 'lock' : article(path.includes('/en/') ? 'en':'zh-CN');
    },
    write(method,path,data) {
      writes.push([method,path,data]);
      if (path === 'git/tags') return {sha:tagId};
      if (path === 'git/refs') return ref = {ref:data.ref,object:{type:'tag',sha:data.sha}};
      if (path === 'releases') return release = { ...data,id:7,assets:[] };
      if (path === 'releases/7') return release = { ...release, ...data };
      throw Error(path);
    },
    upload(input,files) {
      assert.equal(input,tag);
      assert.ok(release.draft);
      for (const file of files) {
        const row = record.files.find(f => f.name === basename(file));
        release.assets.push({id:release.assets.length+10,name:row.name,size:row.size,digest:'sha256:'+row.sha256,state:'uploaded'});
      }
    },
  };
  return api;
}

test('a new candidate increments B independently of the public version and uses one native matrix', () => {
  assert.equal(plan.targets.length,5);
  assert.equal(plan.build,42);
  assert.equal(planBuild({...env,GITHUB_RUN_NUMBER:'43'},config,{version}).build,43);
  assert.equal(planBuild({...env,GITHUB_RUN_NUMBER:'44',RELEASE_TARGET:'0.2.0'},{...config,version:'0.2.0'},{version:'0.2.0'}).build,44);
  for (const input of ['0','01','65536','1.5']) assert.throws(() => planBuild({...env,GITHUB_RUN_NUMBER:input},config,{version}));
  assert.throws(() => planBuild({...env,RELEASE_TARGET:'0.1'},config,{version}));
  assert.throws(() => planBuild(env,{...config,targets:config.targets.slice(1)},{version}));
});

test('machine records and English / Chinese histories match the actual candidate', () => {
  const read = lang => releaseArticle(article(lang),version,lang);
  assert.equal(read('en').history,read('zh-CN').history);
  assert.throws(() => releaseArticle(article('en').replace('Feature','TODO'),version,'en'));
  assert.throws(() => releaseArticle(article('en').replace('12-26','02-30'),version,'en'));
  assert.throws(() => releaseArticle(article('en'),'0.2.0','en'));
});

test('reject mixed builds, modified archives or different signatures before release', async t => {
  await assert.rejects(fixture(t,item => item.build++),/Inconsistent/);
  await assert.rejects(fixture(t,item => item.signing = 'adhoc'),/Inconsistent/);
  const {record,folder} = await fixture(t);
  assert.deepEqual(await readCandidate(folder),record);
  await writeFile(join(folder,record.files[0].name),'changed');
  await assert.rejects(readCandidate(folder),/Changed artifact/);
});

test('development publication fixes a tag and six asset IDs, stability changes metadata only', async t => {
  const {record,folder} = await fixture(t);
  const api = mock(record);
  await publishRelease(dispatch(record),api,folder);
  const dev = verifyRelease(api.release);
  assert.equal(dev.stableAt,null);
  assert.equal(api.release.prerelease,true);
  assert.equal(api.release.make_latest,'false');
  assert.equal(api.release.assets.length,6);
  assert.equal(api.release.name,'Mokrew 0.1.0');
  assert.ok(!api.release.body.split('<!--')[0].includes('0.1.0.42'));
  const count = api.writes.length;
  await publishRelease(dispatch(record),api,folder);
  await assert.rejects(publishRelease({...dispatch(record,'stable'),RELEASE_BUILD:'43'},api),/Stale/);
  assert.equal(api.writes.length,count);
  const stable = await publishRelease(dispatch(record,'stable'),api);
  assert.deepEqual(stable.files,dev.files);
  assert.equal(stable.tagObject,dev.tagObject);
  assert.equal(api.release.make_latest,'true');
  assert.equal(api.release.prerelease,false);
  await publishRelease(dispatch(record,'stable'),api);
  assert.equal(api.writes.length,count + 1);
  await publishRelease(dispatch(record,'withdraw'),api);
  assert.equal(api.release.draft,true);
  await assert.rejects(publishRelease(dispatch(record,'stable'),api),/published version/);
  await assert.rejects(publishRelease(dispatch(record),api,folder),/different draft/);
});

test('no implicit stability, broad version selectors, unapproved actor or changed assets', async t => {
  const {record,folder} = await fixture(t);
  const stable = dispatch(record,'stable');
  for (const input of ['v0.1','0.1','main','latest','v0.1.0','dev']) {
    assert.throws(() => approval({...stable,RELEASE_TARGET:input,RELEASE_CONFIRMATION:'Stabilize Mokrew ' + input}));
  }
  assert.throws(() => approval({...stable,GITHUB_ACTOR:'other'}));
  assert.throws(() => approval({...stable,RELEASE_CONFIRMATION:''}));
  const api = mock(record);
  await assert.rejects(publishRelease(stable,api));
  await publishRelease(dispatch(record),api,folder);
  const count = api.writes.length;
  await assert.rejects(publishRelease({...stable,RELEASE_DIGEST:hash('wrong')},api), /Stale/);
  api.release.assets[0].id++;
  await assert.rejects(publishRelease(stable,api),/assets changed/);
  assert.equal(api.writes.length,count);
});
