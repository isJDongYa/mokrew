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
import { buildId } from '../document-check.mjs';
// Optional independent ISO 29500:2026 comparison for the actual saved
// outputs of check-docx-math-standard. Run in a fresh process so that the
// two revisions of the XML catalog cannot shadow one another.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {loadIsoCatalog} from '../check-docx-iso-catalog.mjs';
import {unzipSync} from 'fflate';
const out=resolve(process.argv[2]),archives=resolve(process.argv[3]);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const report=JSON.parse(readFileSync(join(out,'math-standard.json')));
const build=buildId();
const {validateOoxmlSchema,expected,digest}=await loadIsoCatalog(archives);
const results=[];
for(const family of ['transitional','strict']){
  const path=family==='strict'?'brief.xml':'word/document.xml';
  const part={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
  for(const label of ['nested empty deletion','nested deletion properties']){
    const row=report.schema.find(row=>row.label===label)[family];
    const filename=family+'-'+label.replaceAll(' ','-')+'.docx';
    const bytes=readFileSync(join(out,filename));
    assert.equal(sha(bytes),row.saved);
    const entries=new Map(Object.entries(unzipSync(bytes)));
    const validation=validateOoxmlSchema(entries,[part],family);
    assert.equal(validation.checkedParts,1);
    assert.deepEqual(validation.issues,[]);
    assert.equal(row.errors.length,Number(label==='nested empty deletion'));
    assert.deepEqual(row.revisions.map(change=>[change.id,change.type,change.author,change.date]),[
      ['51','insert','Observer 51','2026-12-16T05:00:00Z'],['52','delete','Observer 52','2026-12-16T05:00:00Z']]);
    results.push({filename,saved:row.saved,retained:row.revisions,ecma:row.errors,iso2026:validation.issues});
  }
}
writeFileSync(join(out,'math-iso.json'),JSON.stringify({
  build,sourceBuild:report.build,validator:digest,expected,results,
},null,2)+'\n');
console.log(results.length,'math control changes compared');
