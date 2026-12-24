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
// Compare the same inputs to the ECMA and ISO 2026 ST_Hint domains.
// Execute after check-docx-font-ownership in a separate process.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {loadIsoCatalog} from '../check-docx-iso-catalog.mjs';

const out=resolve(process.argv[2]),archives=resolve(process.argv[3]);
const {validateOoxmlSchema,expected,digest}=await loadIsoCatalog(archives);
const report=JSON.parse(readFileSync(join(out,'fonts.json')));
const results=[];
for(const family of ['transitional','strict']){
  const ns=family==='strict'?'http://purl.oclc.org/ooxml/wordprocessingml/main':
    'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const path='word/document.xml';
  const part={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'};
  for(const hint of ['default','eastAsia','cs','other']){
    const sample=report.cases.find(row=>row.family===family&&row.label==='hint '+hint);
    const source=Buffer.from('<w:document xmlns:w="'+ns+'"><w:body><w:p><w:r><w:rPr><w:rFonts w:hint="'+hint+
      '"/></w:rPr><w:t>Type</w:t></w:r></w:p></w:body></w:document>');
    assert.equal(createHash('sha256').update(source).digest('hex'),sample.hash);
    assert.equal(sample.valid,hint==='default'||hint==='eastAsia');
    const v=validateOoxmlSchema(new Map([[path,source]]),[part],family);
    assert.equal(v.checkedParts,1);
    assert.equal(v.invalidParts,Number(hint==='other'));
    results.push({family,hint,hash:sample.hash,ecma:sample.valid,iso2026:v.invalidParts===0,issues:v.issues});
  }
}
writeFileSync(join(out,'fonts-iso.json'),JSON.stringify({
  build:buildId(),sourceBuild:report.tree,validator:digest,expected,results,
},null,2)+'\n');
console.log(results.length,'hint variants compared');
