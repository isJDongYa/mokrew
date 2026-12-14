import assert from 'node:assert/strict';
import {test} from 'node:test';
import {join} from 'node:path';
import {execFileSync} from 'node:child_process';
import {readFileSync} from 'node:fs';
import {out,sha,save,sample} from './pdf-core-runtime.mjs';

// The Linux runner boots without network or host file shares. It runs the same
// probe twice and prints the result to its console before shutting down.
test('PDF-K-220 actual host and Linux guest, default and controlled fonts',()=>{
  const font=process.env.MOKREW_PDF_PARITY_FONT;
  const consoleLog=readFileSync(process.env.MOKREW_PDF_LINUX_CONSOLE,'utf8');
  assert.match(consoleLog,/^Linux .*aarch64 GNU\/Linux/m);
  assert.match(consoleLog,/^CHECK_EXIT=0\s*$/m);
  const guest=consoleLog.split(/\r?\n/).filter(l=>l.startsWith('MOKREW_PLATFORM ')).map(l=>JSON.parse(l.slice(16)));
  assert.equal(guest.length,2);
  const host=[];
  for(const [index,mode] of ['default','controlled'].entries()){
    const dest=join(out,mode);
    const env={...process.env};
    delete env.MOKREW_PDF_TEST_FONT_MAP;
    delete env.MOKREW_PDF_INPUT_RECORD;
    if(!index)delete env.MOKREW_PDF_PARITY_FONT;
    execFileSync(process.execPath,['scripts/pdf-core-environment-probe.mjs',process.argv[2],dest],{env,timeout:90000});
    const local=JSON.parse(readFileSync(join(dest,'platform.json')));
    const linux=guest[index];
    host.push(local);
    assert.equal(local.environment.os,'darwin');
    assert.equal(linux.environment.os,'linux');
    for(const key of ['build','probe','identity'])assert.deepEqual(linux[key],local[key]);
    for(const key of ['node','canvas','arch','packages','controlled'])
      assert.deepEqual(linux.environment[key],local.environment[key]);
    if(index)assert.equal(linux.environment.controlled,sha(readFileSync(font)));
    assert.equal(linux.results.length,2);
    assert.equal(local.results.length,2);
    for(const [i,expected] of local.results.entries()){
      const actual=linux.results[i];
      assert.equal(sha(sample(expected.name)),expected.source);
      for(const key of ['source','saved','initial','value','kind','name','pages','revisions']){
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
  console.log('Measured PDF-K-220 byte-identical reopened edits. Pixel matches',JSON.stringify(matching));
});
