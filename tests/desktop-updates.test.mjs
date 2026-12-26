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
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { desktopUpdate, checkApplicationUpdate } from '../dist/tree/node_modules/@mokrew/growth.desktop/dist/updates.js';
import { installedIdentity, installedVersion } from '../dist/tree/node_modules/@mokrew/tree/dist/installation.js';

const target = ({ darwin:'mac',win32:'win',linux:'linux' })[process.platform] + '-' + process.arch;
const local = { version:'0.1.0',build:46 };
const row = { ...local,status:'dev',url:'https://mokrew.com/releases/0.1#v0.1.0',size:400,sha256:'a'.repeat(64) };
const current = { product:'mokrew',target,availability:'available',installed:row,recommended:row,update:null };
const newer = { ...row,version:'0.2.0',build:48,url:'https://mokrew.com/releases/0.2#v0.2.0' };

test('version diagnostics identify exact packages without leaking B into the public version',async t => {
  const path = await mkdtemp(join(tmpdir(),'mk-install-'));
  t.after(() => rm(path,{recursive:true,force:true}));
  const set = build => writeFile(join(path,'package.json'),JSON.stringify({name:'mokrew',version:local.version,build}));
  await set(local.build);
  assert.deepEqual(installedIdentity(path),local);
  assert.equal(installedVersion(path),local.version);
  for (const build of [0,65536,'1']) {
    await set(build);
    assert.throws(() => installedIdentity(path));
  }
});

test('only a matching installation inherits stability, and no downgrade or external redirect is accepted', () => {
  const stable = {...row,status:'stable'};
  assert.deepEqual(desktopUpdate({...current,installed:stable,recommended:stable},target,local),
    {...local,status:'stable',result:'current'});
  assert.equal(desktopUpdate({...current,installed:null},target,local).result,'unknown');
  assert.equal(desktopUpdate({...current,availability:'unavailable',installed:null,recommended:null},target,local).result,'unavailable');
  assert.equal(desktopUpdate({...current,update:newer},target,local).update.version,newer.version);
  for (const bad of [{target:'ios'},{installed:{...stable,build:47}},{update:row},{update:newer,installed:stable},
    {update:{...newer,url:'https://example.org/'}},{product:'mokrew-go'}]) {
    assert.throws(() => desktopUpdate({...current,...bad},target,local));
  }
});

test('About queries local metadata without credentials and preserves the last verified status offline',async t => {
  const profile = await mkdtemp(join(tmpdir(),'mk-update-'));
  t.after(() => rm(profile,{recursive:true,force:true}));
  let input;
  const online = async (url, options) => { input = {url:String(url),options};return Response.json(current) };
  const offline = async () => { throw Error('offline') };
  assert.equal((await checkApplicationUpdate(local,profile,online)).status,'dev');
  assert.equal(input.url,'https://mokrew.com/api/updates/mokrew/' + target + '?version=0.1.0&build=46');
  assert.equal(input.options.credentials,'omit');
  assert.equal(input.options.redirect,'error');
  assert.deepEqual(await checkApplicationUpdate(local,profile,offline),{...local,result:'offline',status:'dev'});
  assert.equal((await checkApplicationUpdate({...local,build:47},profile,offline)).status,undefined);
});
