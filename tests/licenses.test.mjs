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
import { test } from 'node:test';
import { generateKeyPairSync, sign } from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { licensing, quote, licenseText } from '../dist/tree/node_modules/@mokrew/tree/dist/licensing.js';
import { domain, verifyOrder } from '../dist/tree/node_modules/@mokrew/tree/dist/license-grant.js';
import { Host } from '../dist/tree/node_modules/@mokrew/tree/dist/transport.js';
import { inspectPackage } from '../dist/tree/node_modules/@mokrew/growth/dist/catalogue.js';
import { packages, policy, termsId } from '../scripts/license-policy.mjs';
import { verifyTreeLicenses } from '../scripts/stage-licenses.mjs';
import { reserveOrder } from '../scripts/license-ledger.mjs';
import { synchronize } from '../scripts/sync-licenses.mjs';

const read = file => readFileSync(file,'utf8');
const release = JSON.parse(read('dist/tree/LICENSES/release.json'));
const now = Date.parse('2027-01-15T08:00:00Z');
function fixture(t) {
  const directory = mkdtempSync(join(tmpdir(),'mokrew-license-test-'));
  t.after(()=>rmSync(directory,{recursive:true,force:true}));
  const {privateKey,publicKey} = generateKeyPairSync('ed25519');
  const info = {...release,issuers:{test:publicKey.export({type:'spki',format:'pem'})}};
  const base = {order:'ABC',holder:'Test',group:'Group-1',deployment:'office',version:info.version,termsId:info.termsId,
    from:'2027-01-01',until:'2027-01-31', internal:{seats:1,free:1,receiptsUsdCents:50000000,reviewMonth:'2027-01'}};
  function issue(changes={}) {
    const payload = Buffer.from(JSON.stringify({...base,...changes})).toString('base64url');
    return {keyId:'test',payload,signature:sign(null,Buffer.from(domain+payload),privateKey).toString('base64url')};
  }
  const run = (action,args={})=>licensing(directory,info,{action,...args},now);
  return {directory,info,base,issue,run};
}

test('workspace terms match the release, including nested libraries and notices',()=>{
  assert.equal(synchronize(),0);
  assert.equal(release.termsId,termsId());
  assert.equal(release.repository,policy.repository);
  assert.deepEqual(release.issuers,policy.issuers);
  assert.equal(release.components.length,packages().length-1);
  assert.ok(release.components.some(p=>p.name==='@mokrew/xlsx-shared'));
  const tui = release.components.find(p=>p.name==='@mokrew/growth.tui.framework');
  assert.equal(tui.license,'SEE LICENSE IN LICENSE');
  for (const file of ['LICENSE','LICENSE.zh-CN']) assert.equal(read(join('dist/tree',tui.path,file)),read(file));
  assert.doesNotMatch(licenseText('third-party'),/echo[- ]tui/iu);
  assert.doesNotMatch(read(join('dist/tree',tui.path,'THIRD-PARTY-NOTICES.md')),/echo[- ]tui/iu);
  assert.equal(release.notices.some(name=>/qpdf|win-gcc/iu.test(name)),false);
  assert.equal(release.notices.some(name=>/\.(?:js|svg)$/u.test(name)),false);
  assert.equal(licenseText('zh-CN'),read('LICENSE.zh-CN'));
  assert.equal(licenseText('en'),read('LICENSE'));
  assert.equal(licenseText('unknown'),undefined);
  assert.ok(licenseText('third-party').includes('Fira Code'));
  verifyTreeLicenses('dist/tree', JSON.parse(read('dist/tree/tree-lock.json')));
});

test('the release carries the bilingual revision and independent licensing provisions with no fixed release cutoff',()=>{
  assert.equal(release.version,packages()[0].manifest.version);
  assert.ok(!('firstRelease' in release) && !('effectiveDate' in release));
  for (const lang of ['en','zh-CN']) {
    const license = licenseText(lang);
    const grant = license.slice(license.indexOf('\n12.3  '),license.indexOf('\n12.4  '));
    assert.deepEqual([...grant.matchAll(/^      \(([a-e])\) /gmu)].map(match=>match[1]),['a','b','c','d','e']);
    assert.match(grant,lang==='en' ? /absolute discretion/u : /绝对决定权/u);
    for (const text of [grant, ...['Commercial-Grants','MCCALA','Guide'].map(name=>licenseText(name+'-'+lang))]) {
      assert.match(text.replace(/\s+/gu,''), lang==='en' ? /independentcommerciallicense/iu : /独立商业许可/u);
    }
    for (const text of [license,...['Commercial-Grants','MCCALA','Notices'].map(name=>licenseText(name+'-'+lang))]) {
      assert.doesNotMatch(text,/^(?:Effective \d+ \w+ \d{4}|自 \d{4} 年 \d+ 月 \d+ 日起)/mu);
    }
  }
  for (const {directory} of packages()) {
    assert.doesNotMatch(read(join(directory,'NOTICE')), /First covered release|from \d{4}-\d{2}-\d{2}/u);
  }
});

test('the threshold includes exactly USD 500,000 and free seats never imply an order',()=>{
  assert.deepEqual(quote(50_000_000,21),{receiptsUsdCents:50_000_000,seats:21,free:20,paid:1,requiresOrder:true});
  assert.equal(quote(50_000_001,3).paid,3);
  assert.throws(()=>quote(-1,1));
});

test('offline proof is bound to issuer, version, exact text, term and authorized scopes',t=>{
  const {info,issue,base} = fixture(t);
  const signed = issue();
  assert.equal(verifyOrder(signed,info,now).order,'ABC');
  for (const bad of [
    {...signed,signature:'A'.repeat(86)}, {...signed,keyId:'other'}, {...signed,payload:issue({holder:'Other'}).payload},
    issue({termsId:'other'}),issue({version:'2.0.0'}),issue({until:'2027-01-12'}),issue({from:'2027-01-20'}),
    issue({internal:{...base.internal,receiptsUsdCents:50000001}}),issue({internal:{...base.internal,seats:21,free:21}}),
    issue({special:{rights:['anything'],scope:'all',operators:1,zeroFee:true}}),
  ]) assert.throws(()=>verifyOrder(bad,info,now));
  const internal={...base.internal,receiptsUsdCents:50000001,transition:{firstCrossing:'2027-01-01',existingSeats:1}};
  assert.throws(()=>verifyOrder(issue({internal}),info,now));
  assert.ok(verifyOrder(issue({internal,until:'2027-01-30'}),info,now));
  assert.throws(()=>verifyOrder(signed,info,Date.parse('2027-01-31T16:00:00Z')));
});

test('separate assent, monthly replacement, reuse prevention and independent B access',t=>{
  const {info,run,issue} = fixture(t);
  const user = {name:'Example',authority:'Self',language:'en'};
  assert.throws(()=>run('accept',{...user,termsId:'old'}));
  assert.equal(run('status').acceptance,undefined);
  assert.equal(run('accept',{...user,termsId:info.termsId}).acceptance.name,'Example');
  assert.equal(run('status').orders.length,0);
  const document = issue({special:{rights:['service'],scope:'Tenant 1',operators:1,zeroFee:false}});
  run('import',{document});
  assert.throws(()=>run('import',{document}));
  assert.throws(()=>run('import',{document:issue({order:'DEF',internal:{seats:20,free:20,receiptsUsdCents:1,reviewMonth:'2027-01'}})}));
  const actor = {order:'ABC',operator:'u1',kind:'internal',deployment:'office'};
  run('add',actor);
  assert.equal(run('check',actor).authorized,true);
  assert.throws(()=>run('check',{...actor,deployment:'other'}));
  assert.throws(()=>run('add',{...actor,operator:'u2'}));
  assert.throws(()=>run('replace',{...actor,next:'u2'}));
  run('replace',{...actor,next:'u2',reason:'offboarding'});
  assert.throws(()=>run('check',actor));
  assert.throws(()=>run('replace',{...actor,operator:'u2',next:'u1',reason:'rotation'}));
  run('remove',{...actor,operator:'u2'});
  assert.throws(()=>run('add',{...actor,operator:'u3'}));
  const service = {...actor,kind:'special',right:'service'};
  run('add',service);
  assert.equal(run('check',service).scope,'Tenant 1');
  assert.throws(()=>run('check',{...service,right:'distribution'}));
});

test('the public HTTP surface is read only and excludes license records',async t=>{
  const directory = mkdtempSync(join(tmpdir(),'mokrew-legal-host-'));
  const host = await Host.open(directory,{port:0});
  t.after(async ()=>{ try { await host.close() } finally { rmSync(directory,{recursive:true,force:true}) } });
  const get = path=>fetch(host.address.url+path);
  assert.equal(await (await get('/license')).text(),read('LICENSE'));
  assert.equal(await (await get('/license/zh-CN')).text(),read('LICENSE.zh-CN'));
  assert.equal((await (await get('/license/source')).json()).termsId,termsId());
  assert.equal((await get('/license/records.json')).status,404);
  assert.equal((await fetch(host.address.url+'/api/license',{method:'POST',body:'{"action":"status"}'})).status,401);
  const local = await fetch(host.address.url+'/api/license',{method:'POST',headers:{'x-mokrew-entry':'web',
    'x-mokrew-web-origin':new URL(host.address.url).origin,'content-type':'application/json'},body:'{"action":"status"}'});
  assert.deepEqual(await local.json(),{orders:[]});
});

test('Growth packaging preserves independent licensing without injecting official terms',t=>{
  const {directory} = fixture(t);
  const plugin=join(directory,'sample.plugin');
  const run=(...args)=>execFileSync(process.execPath,['scripts/growth.mjs',...args],{encoding:'utf8'});
  run('create',plugin);
  const path = join(plugin,'package.json');
  writeFileSync(path,JSON.stringify({...JSON.parse(read(path)),license:'MIT'}));
  writeFileSync(join(plugin,'LICENSE'),'Independent notice');
  const output=join(directory,'sample.growth');
  run('pack',plugin,output);
  const archive=JSON.parse(read(output));
  assert.equal(archive.digest,inspectPackage(plugin).evidence);
  assert.equal(inspectPackage(plugin).license,'MIT');
  assert.equal(Buffer.from(new Map(archive.files).get('LICENSE'),'base64').toString(),'Independent notice');
  assert.equal(new Map(archive.files).has('LICENSE.zh-CN'),false);
});

test('issuer ledger shares the ceiling across overlapping deployments, even across key rotation',t=>{
  const {directory,base} = fixture(t);
  const make = (order,free,from=base.from) => ({...base,order,from,internal:{...base.internal,free,seats:free}});
  reserveOrder(directory,make('A',14),'a');
  reserveOrder(directory,make('A',14),'a');
  assert.throws(()=>reserveOrder(directory,make('A',15),'changed'));
  reserveOrder(directory,make('B',6,'2027-01-10'),'b');
  assert.throws(()=>reserveOrder(directory,make('C',1),'c'));
  reserveOrder(directory,{...make('D',20,'2027-02-01'),until:'2027-02-28'},'d');
  reserveOrder(directory,{...make('E',20),group:'Another'},'e');
});
