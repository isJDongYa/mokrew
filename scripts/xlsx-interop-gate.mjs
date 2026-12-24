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
// Compare two independently captured runs. A review is bound to a concrete
// baseline file. Never update it from the candidate, even when a test fails.
import {readFileSync} from 'node:fs';
import {createHash} from 'node:crypto';
import assert from 'node:assert/strict';

const hash=bytes=>createHash('sha256').update(bytes).digest('hex');
export function compareXlsxEvidence(baseline,actual) {
  for(const key of ['version','input','matrix','product','locale']){
    assert.ok(baseline[key],key);
    assert.equal(actual[key],baseline[key],key);
  }
  assert.equal(baseline.exhaustiveInput,actual.exhaustiveInput);
  const expectedRows=[...baseline.rows,...(baseline.fullCatalog??[])];
  const actualRows=[...actual.rows,...(actual.fullCatalog??[])];
  const rows=new Map(actualRows.map(row=>[row.address,row]));
  assert.equal(rows.size,actualRows.length,'duplicate address');
  assert.equal(rows.size,expectedRows.length,'sample count');
  for(const item of expectedRows){
    const row=rows.get(item.address);
    const at=item.name+' '+item.address;
    assert.ok(row,at+' missing');
    rows.delete(item.address);
    for(const key of ['name','expression','initial','variant','formulaState','comparison']){
      assert.equal(row[key],item[key],at+' '+key);
    }
    for(const key of ['f','attrs','type'])assert.deepEqual(row.external[key],item.external[key],at+' '+key);
    for(const key of ['mokrew','external']){
      const a=key==='external'?row.external.value:row.mokrew;
      const b=key==='external'?item.external.value:item.mokrew;
      if(typeof b!=='number')assert.deepEqual(a,b,at+' '+key);
      else {
        const allowed=['RATE','ZTEST','Z.TEST'].includes(item.name)?1e-13:Math.max(1e-12,Math.abs(b)*1e-12);
        assert.ok(typeof a==='number'&&Number.isFinite(a)&&Math.abs(a-b)<=allowed,at+' '+key+' numeric drift');
      }
    }
  }
  assert.equal(rows.size,0);
}

export function validateXlsxCapture(baselineFile,candidateFile,review) {
  const baseline=readFileSync(baselineFile);
  const expected=JSON.parse(baseline);
  assert.ok(review.reviewedBy && review.reason && review.release);
  assert.equal(review.productVersion,expected.product);
  assert.equal(review.baselineSha256,hash(baseline));
  const candidate=JSON.parse(readFileSync(candidateFile));
  assert.equal(expected.rows.filter(r=>r.variant==='上轮输入').length,424);
  assert.ok(expected.rows.length>=656);
  assert.equal(expected.fullCatalog.length,477);
  compareXlsxEvidence(expected,candidate);
  return {samples:expected.rows.length+expected.fullCatalog.length,product:expected.product,review:review.release};
}

export function negativeControls(reference) {
  const mutations=[
    data=>{data.rows.find(r=>r.external.type==='e'&&r.external.value==='#NAME?').external.value='#REF!'},
    data=>{data.rows.find(r=>r.external.f).external.f=null},
    data=>{data.rows.find(r=>typeof r.external.value==='number').external.value+=100},
    data=>{data.rows.find(r=>r.comparison==='相符').comparison='数值差异'},
    data=>{data.rows.pop()},
    data=>{data.rows.push({...data.rows[0],address:'XFD1'})},
    data=>{data.rows[0].initial='FALSE()'},
    data=>{data.product+='+'},
  ];
  for(const mutate of mutations){
    const altered=structuredClone(reference);
    mutate(altered);
    assert.throws(()=>compareXlsxEvidence(reference,altered),assert.AssertionError);
  }
  return mutations.length;
}
