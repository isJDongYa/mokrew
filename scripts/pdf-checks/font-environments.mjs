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
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { out, sha, save, sample } from './support/runtime.mjs';
import { buildId } from '../document-check.mjs';

const probe=fileURLToPath(new URL('./support/host-fonts.mjs',import.meta.url));
const modes=['default','controlled'];
const fields=['source','saved','initial','value','kind','name','pages','revisions'];

function hostProbe(mode){
  const dest=join(out,mode);
  const env={...process.env,MOKREW_CHECKLIST_SAVED:dest};
  if(mode==='default')delete env.MOKREW_PDF_PARITY_FONT;
  execFileSync(process.execPath,[probe],{env,timeout:90000});
  const local=JSON.parse(readFileSync(join(dest,'pdf-host-fonts','platform.json')));
  assert.equal(local.build,buildId());
  assert.equal(local.probe,sha(readFileSync(probe)));
  assert.equal(local.environment.os,process.platform);
  assert.equal(local.results.length,2);
  for(const result of local.results){
    assert.equal(sha(sample(result.name)),result.source);
    assert.equal(result.pixels.length,result.pages);
  }
  return local;
}

function checkHost(host,controlled){
  const [normal,selected]=host;
  assert.equal(normal.environment.controlled,undefined);
  assert.equal(selected.environment.controlled,controlled);
  assert.deepEqual(normal.identity,selected.identity);
  for(const [i,result] of selected.results.entries()){
    for(const key of fields)assert.equal(result[key],normal.results[i][key]);
    if(result.kind==='table')assert.ok(result.fonts.some(f=>f[3]===controlled));
    if(result.kind==='field')assert.deepEqual(result.pixels,normal.results[i].pixels);
  }
}

test('Reopened CID fields and table edits with default and controlled fonts',()=>{
  const font=process.env.MOKREW_PDF_PARITY_FONT;
  assert.ok(font,'Set MOKREW_PDF_PARITY_FONT to the controlled monospaced test font.');
  const controlled=sha(readFileSync(font));
  const host=modes.map(hostProbe);
  checkHost(host,controlled);
  save('host',{host,unverified:['Windows','Linux guest','Linux desktop']});
});
