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
// Use the existing reference edits and verify every persisted stage independently.
// Optional arguments are complete desktop directories, each named CODE/MODE.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { documentSamples, buildId } from './document-check.mjs';
import { changedParts, sha256 } from './pptx-external-agent-roundtrip.mjs';
import { referenceCases } from './pptx-handoff-references.mjs';
import { verifyParts } from './pptx-checks/support/verify-parts.mjs';

const { fixtures, sample, output }=documentSamples('pptx','handoff-references');
const out=mkdtempSync(join(output,'run-'));
const suite=fileURLToPath(new URL('./check-pptx-handoff-stages.mjs',import.meta.url));
const env={...process.env,MOKREW_HANDOFF_UI_SET:'references'};
delete env.NODE_TEST_CONTEXT;
const codes=Object.keys(referenceCases);
assert.equal(codes.length,8);
for(const name of Object.values(referenceCases)) sample(name);
execFileSync(process.execPath,['--test-name-pattern=^('+codes.join('|')+') ',suite,fixtures,out],{env,stdio:'inherit'});
for(const [code,name] of Object.entries(referenceCases)) {
  const folder=join(out,code);
  const original=sample(name);
  const input=readFileSync(join(folder,'input.pptx'));
  const report=JSON.parse(readFileSync(join(folder,'report.json')));
  assert.equal(report.tree,buildId());
  assert.equal(report.fixture,name);
  assert.equal(report.source,sha256(input));
  if(code==='P080Table') {
    assert.equal(report.original,sha256(original));
    assert.deepEqual(report.preparation.operation,{
      kind:'presentation.setChartDataTable',slideId:'257',shapeId:'6',visible:true,
      horizontal:true,vertical:true,outline:true,keys:true,
    });
    assert.deepEqual(changedParts(original,input),['ppt/charts/chart1.xml']);
    assert.deepEqual(report.preparation.changed,['ppt/charts/chart1.xml']);
  } else assert.deepEqual(input,original);
}
verifyParts('handoff-reference-parts',[out,...process.argv.slice(2).map(path=>resolve(path))],{schemas:false});
