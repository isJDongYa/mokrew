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
import { desktopOutputs } from './support/desktop-outputs.mjs';
import { fixtures, out, sample, sha, verifier } from './support/runtime.mjs';

test('Match the two transparency fixtures and reopen the five actual print scenarios',()=>{
  const folders=Object.fromEntries(['pdfMixedPrint','pdfOccludedPrint','pdfPrintLifetime','pdfPrintLayout','pdfOutputForms']
    .map(name=>[name,desktopOutputs(name)]));
  for(const key of ['pdfMixedPrint','pdfOccludedPrint']){
    const plan=JSON.parse(readFileSync(join(folders[key],'mixed.json')));
    assert.equal(sha(sample(plan.name)),plan.source);
  }
  const report=JSON.parse(readFileSync(join(folders.pdfPrintLifetime,'lifetime.json')));
  assert.equal(sha(sample(report.file)),report.source);
  sample('pdf-14-form-tree-and-validation.pdf');
  sample('pdf-59-canal-print-range-and-paper.pdf');
  for(const file of ['mixed-print','printed-pages']){
    const script=fileURLToPath(new URL('./support/'+file+'.py',import.meta.url));
    execFileSync(verifier,[script,fixtures,out],{input:JSON.stringify(folders),stdio:['pipe','inherit','inherit'],timeout:90000});
  }
});
