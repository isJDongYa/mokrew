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
// Usage: node scripts/pdf-checks/support/linux-fonts.mjs /path/to/host.json
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { sha, save, sample } from './runtime.mjs';
import { buildId } from '../../document-check.mjs';

const fields=['source','saved','initial','value','kind','name','pages','revisions'];

// The Linux guest prints one JSON record per run to its console.
function compareLinux(host,path,controlled){
  const consoleLog=readFileSync(path,'utf8');
  assert.match(consoleLog,/^Linux .*aarch64 GNU\/Linux/m);
  assert.match(consoleLog,/^CHECK_EXIT=0\s*$/m);
  const guest=consoleLog.split(/\r?\n/).filter(l=>l.startsWith('MOKREW_PLATFORM ')).map(l=>JSON.parse(l.slice(16)));
  assert.equal(guest.length,2);
  for(const [index,local] of host.entries()){
    const linux=guest[index];
    assert.equal(local.environment.os,'darwin');
    assert.equal(linux.environment.os,'linux');
    for(const key of ['build','probe','identity'])assert.deepEqual(linux[key],local[key]);
    for(const key of ['node','canvas','arch','packages','controlled'])
      assert.deepEqual(linux.environment[key],local.environment[key]);
    if(index)assert.equal(linux.environment.controlled,controlled);
    assert.equal(linux.results.length,2);
    for(const [i,expected] of local.results.entries()){
      const actual=linux.results[i];
      for(const key of fields){
        assert.equal(actual[key],expected[key]);
        if(index)assert.equal(actual[key],guest[0].results[i][key]);
      }
      assert.equal(expected.pixels.length,expected.pages);
      assert.equal(actual.pixels.length,actual.pages);
      if(index || actual.kind==='field')assert.deepEqual(actual.pixels,expected.pixels);
      if(index && actual.kind==='table'){
        assert.ok(actual.fonts.some(f=>f[3]===linux.environment.controlled));
        assert.deepEqual(actual.fonts,expected.fonts);
      }
    }
  }
  const matching=guest.map((sample,n)=>sample.results.map((r,i)=>r.pixels.map((p,j)=>p.sha===host[n].results[i].pixels[j].sha)));
  save('comparison',{host,guest,matching,linuxConsole:sha(consoleLog),unverified:['Windows','Linux desktop']});
}

const path=process.env.MOKREW_PDF_LINUX_CONSOLE;
assert.ok(path,'Set MOKREW_PDF_LINUX_CONSOLE to the Linux guest console.');
const {host}=JSON.parse(readFileSync(process.argv[2]));
assert.equal(host.length,2);
const controlled=sha(readFileSync(process.env.MOKREW_PDF_PARITY_FONT));
assert.equal(host[0].environment.controlled,undefined);
assert.equal(host[1].environment.controlled,controlled);
for(const local of host){
  assert.equal(local.build,buildId());
  assert.equal(local.probe,sha(readFileSync(new URL('./host-fonts.mjs',import.meta.url))));
  assert.equal(local.results.length,2);
  for(const result of local.results)assert.equal(sha(sample(result.name)),result.source);
}
compareLinux(host,path,controlled);
