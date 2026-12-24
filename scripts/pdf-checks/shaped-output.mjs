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
import { engine, sample, save, sha, read, out, verifier } from './support/runtime.mjs';
import { buildId } from '../document-check.mjs';
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fileURLToPath } from 'node:url';
import assert from 'node:assert/strict';
import test from 'node:test';
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { targets, source } from '../pdf-core-shaping-inputs.mjs';

const {createPdf2DocumentSession:open}=await engine('editing/pdfDocumentSession');
const tree=buildId();
const native=join(dirname(out),'pdf-shaped-clusters');
const desktop=desktopOutputs('pdfCoreShaping');
test('PDF-K-098 new process reopen, independent extraction, positions, glyph IDs and painted masks',()=>{
  const original=sample(source);
  const jobs=[];
  const add=(dir,name,t,text)=>{
    const file=join(dir,name+'.pdf');
    const bytes=readFileSync(file);
    assert.ok(bytes.subarray(0,original.length).equals(original));
    const doc=open(file,bytes);
    const items=read(doc.ast(),{scope:'text',page:1,glyphDetails:true}).items;
    assert.deepEqual(items.map(i=>i.text),[text,'Unchanged footer']);
    assert.ok(items[0].shaped);
    assert.deepEqual(items[0].actions,['replaceTextWithFont']);
    doc.close();
    jobs.push({file,case:t,text,font:join(process.env.MOKREW_PDF_SHAPING_FONTS,t.family,'400Regular',t.file)});
  };
  const receipt=JSON.parse(readFileSync(join(native,'agent.json')));
  assert.equal(receipt.build,tree);
  assert.deepEqual(receipt.subprocesses,[]);
  for(const t of targets){
    add(native,t.key,t,t.text);
    add(native,t.key+'-again',t,t.again);
    add(desktop,t.key,t,t.text);
  }
  add(native,'agent',targets.at(-1),targets.at(-1).text);
  const run=JSON.parse(execFileSync(verifier,[fileURLToPath(new URL('./support/shaped-glyphs.py',import.meta.url))],
    {input:JSON.stringify(jobs),encoding:'utf8'}));
  assert.equal(run.records.length,10);
  for(const [i,row] of run.records.entries()){
    row.origin=jobs[i].file.startsWith(desktop)?'desktop':'native';
    assert.equal(sha(readFileSync(jobs[i].file)),row.sha);
  }
  save('independent',{...run,tree,original:sha(original)});
});
