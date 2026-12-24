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
import { readFileSync } from 'node:fs';

// A refusal is replayed separately so it cannot occupy the example slot
// for a command that also needs a successful save and reopen.
export const unsafeSaveFixtures = new WeakSet();

export function checkEntries(actors, requireControl = true) {
  let controls = 0;
  for(const row of actors){
    if (row.control) {
      assert.equal(row.control, 'unsafe-relationship');
      assert.equal(row.script, 'object-identities.mjs');
      assert.deepEqual(row.kinds, ['sheet.addShape']);
      assert.deepEqual(row.session, { ...unsafe, unchanged: true });
      assert.equal(row.passed, undefined);
      controls++;
    } else {
      assert.equal(row.passed,true,row.kinds.join(','));
      assert.match(row.session.hash,/^[0-9a-f]{64}$/u);
    }
    assert.deepEqual(row.session,row.agent);
    assert.deepEqual(row.session,row.human);
    assert.equal(row.branches.permission,'denied');
    assert.equal(row.branches.invalid,'rejected');
    assert.equal(row.branches.stale,'rejected');
    for(const actor of ['agent','human']){
      const branch=row.branches[actor];
      assert.equal(branch.history,actor==='agent'?'human':'agent');
      assert.equal(branch.invalid,'XLSX_UNSUPPORTED_PROTOCOL');
      assert.equal(branch.stale,'XLSX_STALE_REVISION');
      assert.equal(branch.reuse,'XLSX_REQUEST_REUSED');
      assert.equal(branch.retry,'one-edit');
      assert.ok(branch.permission);
    }
  }
  assert.equal(controls, requireControl ? 1 : 0, 'Unsafe entry control count');
  if (requireControl) assert.ok(actors.some(row => row.passed && row.script === 'object-identities.mjs' &&
    row.kinds.includes('sheet.addShape')), 'Missing repaired shape entry replay');
  assert.ok(actors.length-controls>=211,'Missing three-entry comparisons');
  return controls;
}

// This fixture contains a deliberately invalid URI. A refusal is evidence for
// the safety check only. The repaired copy must separately pass both writers.
const unsafe = {code:'XLSX_UNSAFE_SAVE',issues:[{
  code:'invalid-relationship',object:'xl/worksheets/_rels/sheet1.xml.rels#rSurveyUriDiagnostic',effect:'blocked',
}]};

export function checkOutputs(compiled, requireControl = true) {
  let controls=0;
  for(const row of compiled){
    const label=row.script+' '+row.kinds.join(',');
    assert.match(row.ast,/^[0-9a-f]{64}$/u,label);
    assert.equal(row.code,undefined,label);
    if(row.failures){
      assert.equal(row.script,'object-identities.mjs',label);
      assert.deepEqual(row.kinds,['sheet.addShape'],label);
      assert.deepEqual(row.failures,{incremental:unsafe,full:unsafe},label);
      assert.deepEqual(Object.keys(row).sort(),['ast','failures','kinds','script'],label);
      controls++;
      continue;
    }
    assert.deepEqual(row.unplanned,[],label);
    assert.equal(row.ast,row.incremental,label);
    assert.equal(row.ast,row.full,label);
    assert.equal(row.sameAst,true,label);
    assert.equal(row.sameFiles,true,label);
  }
  assert.equal(controls,requireControl?1:0,'Invalid relationship control count');
  if(requireControl)assert.ok(compiled.some(row=>!row.failures&&row.script==='object-identities.mjs'&&
    row.kinds.includes('sheet.addShape')),'Missing repaired shape round trip');
  assert.ok(compiled.length-controls>=231,'Missing compiler comparisons');
  return controls;
}

if(import.meta.main){
  const [, ,area,file]=process.argv;
  const rows=readFileSync(file,'utf8').trimEnd().split('\n').map(JSON.parse);
  if(area==='入口'){
    const controls=checkEntries(rows);
    console.log('Three-entry comparisons',rows.length-controls,'expected refusals',controls);
  } else {
    assert.equal(area,'编译');
    const controls=checkOutputs(rows);
    console.log('Compiler comparisons',rows.length-controls,'expected refusals',controls);
  }
}
