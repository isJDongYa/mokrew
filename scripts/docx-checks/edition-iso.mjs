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
// Independent 2026 edition run, outside the process using the ECMA catalog.
import assert from 'node:assert/strict';
import {readFileSync,writeFileSync,mkdirSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {unzipSync} from 'fflate';
import {loadIsoCatalog} from '../check-docx-iso-catalog.mjs';
import {editionInputs,readSource,sha} from '../docx-edition-inputs.mjs';
const out=resolve(process.argv[3]),archives=resolve(process.argv[4]);
mkdirSync(out,{recursive:true});
const source=readSource(resolve(process.argv[2]));
const {validateOoxmlSchema,expected,digest}=await loadIsoCatalog(archives);
const results=[];
for(const {name,family,part,bytes,ecma,iso,sourceHash,partHash} of editionInputs(source)){
  const entries=new Map(Object.entries(unzipSync(bytes)));
  const result=validateOoxmlSchema(entries,[part],family);
  const actual=iso==='reject'?'reject':result.invalidParts?'invalid':'valid';
  if(iso==='reject')assert.match(result.issues[0].detail,/MustUnderstand|must understand|understand.*namespace/iu);
  else assert.equal(result.checkedParts,1);
  assert.equal(actual,iso,name+' '+JSON.stringify(result.issues));
  results.push({name,family,sourceHash,partHash,expected:iso,actual,ecma,issues:result.issues});
}
assert.equal(results.length,108);
assert.equal(results.filter(r=>r.actual!==r.ecma).length,6);
writeFileSync(join(out,'iso.json'),JSON.stringify({tree:buildId(),
  source:sha(source),archives:expected,validator:digest,results},null,2)+'\n');
console.log('ISO 2026',results.length,'cases,',results.filter(r=>r.actual==='invalid').length,'invalid, 6 differences');
