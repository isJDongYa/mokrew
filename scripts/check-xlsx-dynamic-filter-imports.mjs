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
import {after,test} from 'node:test';
import {readFileSync,writeFileSync} from 'node:fs';
import {join,dirname} from 'node:path';
import {unzipSync} from 'fflate';
import {open,read,sha} from './xlsx-function-roundtrip.mjs';

const dir=process.env.MOKREW_XLSX_DYNAMIC_IMPORT;
const report=process.argv[3];
const records=[];
const reportPart='xl/pivotTables/pivotTable5.xml';
const sources=[
  ['autofilter2.xlsx','transitional',['M4']],
  ['DynamicAutoFilter.xlsx','transitional',['aboveAverage','belowAverage']],
  ['filter_type.xlsx','strict',['M6'],true],
  ['filter-type-iso-dates.xlsx','strict',['M6']],
];
function inspect(session) {
  const result=session.inspectPackage({view:'workbook-package',section:'compatibility-lexicals',query:'dynamic-filter'});
  assert.equal(result.rows.length,result.total);
  return result.rows.map(row=>({sheet:row.sheet,range:row.reference,part:row.part,
    ...Object.fromEntries(row.details.map(({key,value})=>[key,value]))}));
}
for(const [file,family,criteria,legacyDate] of sources){
  test('native filter and threshold preservation in '+file,()=>{
    const original=readFileSync(join(dir,file));
    const session=open(file,original,{preview:false});
    try{
      assert.equal(session.ast().workbook.conformance,family);
      const fields=inspect(session);
      const first=fields[0];
      const owner=Array.from(session.ast().worksheets.values()).find(v=>v.name===first.sheet).id;
      assert.deepEqual(fields.map(r=>r.type),criteria);
      assert.equal(sha(session.serialize()),sha(original));
      for(const field of fields){
        assert.equal(field.conformance,family);
        assert.equal(field.val,field.type.endsWith('Average')?'3':undefined);
        assert.equal(field.valIso,undefined);assert.equal(field.maxValIso,undefined);
        assert.equal(field.maxVal,undefined);assert.equal(field.warning,undefined);
      }
      if(family==='strict'){
        assert.equal(first.part,reportPart);
        assert.equal(first.pivotFilterId,'3');assert.equal(first.field,'1');
      }
      const result={file,family,source:sha(original),fields,outputs:[]};
      const cell='AA99';
      session.apply({kind:'sheet.setCell',sheet:owner,cell,value:64});
      assert.equal(read(session,cell,owner).value,64);
      assert.ok(session.undo());
      assert.deepEqual(inspect(session),fields);
      assert.equal(sha(session.serialize()),sha(original));
      assert.ok(session.redo());
      assert.equal(read(session,cell,owner).value,64);
      for(const mode of ['incremental','full']){
        if(legacyDate){
          // Strict has no numeric refreshedDate attribute. Reject the edit
          // without rewriting the original cache or dropping its predicate.
          assert.throws(()=>session.compile({mode}),error=>{
            result.outputs.push({mode,rejection:error.message});
            return /pivotCacheDefinition.*unexpected @refreshedDate/.test(error.message);
          });
          assert.deepEqual(inspect(session),fields);
          continue;
        }
        const {bytes,report:plan}=session.compile({mode});
        if(mode==='incremental')assert.deepEqual(plan.unplanned,[]);
        if(family==='strict')assert.equal(sha(unzipSync(bytes)[reportPart]),sha(unzipSync(original)[reportPart]));
        const again=open(file,bytes,{preview:false});
        try{
          assert.equal(again.ast().workbook.conformance,family);
          assert.equal(read(again,cell,owner).value,64);
          assert.deepEqual(inspect(again),fields);
          const output=mode+'-'+file;
          if(report)writeFileSync(join(dirname(report),output),bytes);
          result.outputs.push({mode,output,sha256:sha(bytes),cell,value:64});
        }finally{again.close()}
      }
      if(legacyDate){
        assert.ok(session.undo());
        assert.equal(sha(session.serialize()),sha(original));
      }
      records.push(result);
    }finally{session.close()}
  });
}
after(()=>{if(report)writeFileSync(report,JSON.stringify(records,null,2)+'\n')});
