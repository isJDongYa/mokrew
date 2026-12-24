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
// Re-check the saved output of check-docx-revision-xsd in a separate process.
import assert from 'node:assert/strict';
import {createHash} from 'node:crypto';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,resolve} from 'node:path';
import {loadIsoCatalog} from '../check-docx-iso-catalog.mjs';
import {unzipSync} from 'fflate';
const out=resolve(process.argv[2]),archives=resolve(process.argv[3]);
const sha=bytes=>createHash('sha256').update(bytes).digest('hex');
const report=JSON.parse(readFileSync(join(out,'revision-xsd.json')));
const build=buildId();
const {validateOoxmlSchema,expected,digest}=await loadIsoCatalog(archives);
const results=[];
const catalog={build,sourceBuild:report.build,validator:digest,expected,results};
const dump=()=>writeFileSync(join(out,'revision-iso.json'),JSON.stringify(catalog,null,2)+'\n');
try{
  for(const family of ['transitional','strict']){
    for(const [index,row] of report.cases.entries()){
      const path=row.part==='main'?(family==='strict'?'brief.xml':'word/document.xml'):'word/'+row.part+'.xml';
      const part={path,contentType:'application/vnd.openxmlformats-officedocument.wordprocessingml.'+
        (row.part==='main'?'document.main':row.part)+'+xml'};
      const bytes=readFileSync(join(out,'saved',family+'-'+index+'.docx'));
      assert.equal(sha(bytes),row[family].saved);
      const entries=new Map(Object.entries(unzipSync(bytes)));
      const validation=validateOoxmlSchema(entries,[part],family);
      assert.equal(validation.checkedParts,1);
      const issues=validation.issues.map(({xpath,detail})=>({xpath,detail}));
      // ECMA uses CT_RPrChange for this nested deletion, ISO 2026 uses
      // CT_MathCtrlDel, whose property child is optional.
      const valid=row.label==='math control none'||row[family].expected;
      results.push({index,family,saved:row[family].saved,valid,issues});
      assert.equal(!issues.length,valid,JSON.stringify({index,family,row,issues}));
    }
  }
}finally{dump()}
console.log(results.length,'saved packages compared');
